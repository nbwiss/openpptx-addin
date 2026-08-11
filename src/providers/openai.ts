/**
 * OpenAI-compatible chat completions: any base URL that speaks that shape,
 * including local gateways (Ollama, LiteLLM, vLLM, LM Studio) and the
 * OpenAI-compatible fronts most vendors ship.
 *
 * This wire is lossier than the Messages API. Thinking blocks cannot be round-
 * tripped, so reasoning text is surfaced to the user and then dropped from the
 * history rather than replayed as forged assistant content. Prompt caching is
 * implicit where a vendor offers it at all, so no cache_control is sent.
 */
import type { ProviderId, Secrets, Settings } from "../lib/store.ts";
import { readSse } from "./sse.ts";
import { parseModelRecord } from "./anthropic.ts";
import { ProviderError } from "./types.ts";
import type { CompletionRequest, ContentBlock, ModelRecord, Provider, StreamEvent, Usage } from "./types.ts";

interface OpenAiMessage {
  role: "system" | "user" | "assistant" | "tool";
  content?: string | Array<Record<string, unknown>>;
  tool_calls?: Array<{ id: string; type: "function"; function: { name: string; arguments: string } }>;
  tool_call_id?: string;
}

function blocksToContent(blocks: ContentBlock[]): string | Array<Record<string, unknown>> {
  const parts: Array<Record<string, unknown>> = [];
  for (const block of blocks) {
    if (block.type === "text") parts.push({ type: "text", text: block.text });
    else if (block.type === "image") {
      parts.push({
        type: "image_url",
        image_url: { url: `data:${block.source.media_type};base64,${block.source.data}` },
      });
    }
  }
  if (parts.length === 1 && parts[0].type === "text") return String(parts[0].text);
  return parts.length ? parts : "";
}

/** Flattens the internal message list into the OpenAI shape. */
function toOpenAiMessages(req: CompletionRequest): OpenAiMessage[] {
  const out: OpenAiMessage[] = [];
  const system = req.system.map((s) => s.text).join("\n\n");
  if (system) out.push({ role: "system", content: system });

  for (const message of req.messages) {
    if (message.role === "assistant") {
      const toolCalls = message.content.filter((b) => b.type === "tool_use");
      const text = message.content
        .filter((b): b is Extract<ContentBlock, { type: "text" }> => b.type === "text")
        .map((b) => b.text)
        .join("");
      out.push({
        role: "assistant",
        content: text || undefined,
        ...(toolCalls.length
          ? {
              tool_calls: toolCalls.map((b) => {
                const call = b as Extract<ContentBlock, { type: "tool_use" }>;
                return {
                  id: call.id,
                  type: "function" as const,
                  function: { name: call.name, arguments: JSON.stringify(call.input ?? {}) },
                };
              }),
            }
          : {}),
      });
      continue;
    }

    // A user turn carrying tool results becomes one `tool` message per result,
    // followed by whatever the user actually said.
    const results = message.content.filter((b) => b.type === "tool_result");
    for (const block of results) {
      const result = block as Extract<ContentBlock, { type: "tool_result" }>;
      out.push({ role: "tool", tool_call_id: result.tool_use_id, content: result.content });
    }
    const rest = message.content.filter((b) => b.type !== "tool_result");
    if (rest.length) out.push({ role: "user", content: blocksToContent(rest) });
  }

  return out;
}

export class OpenAiCompatibleProvider implements Provider {
  readonly supportsPromptCaching = false;

  readonly id: ProviderId;
  readonly label: string;
  readonly #settings: Settings;
  readonly #secrets: Secrets;

  constructor(id: ProviderId, label: string, settings: Settings, secrets: Secrets) {
    this.id = id;
    this.label = label;
    this.#settings = settings;
    this.#secrets = secrets;
  }

  #base(): string {
    const base = (this.#settings.baseUrl || "").replace(/\/+$/, "");
    if (!base) {
      throw new ProviderError(`Set the base URL for ${this.label} in Settings → Provider.`);
    }
    return base;
  }

  #headers(): Record<string, string> {
    return {
      "content-type": "application/json",
      // A local gateway usually needs no key at all; only send one if set.
      ...(this.#secrets.apiKey ? { authorization: `Bearer ${this.#secrets.apiKey}` } : {}),
    };
  }

  async *stream(req: CompletionRequest): AsyncGenerator<StreamEvent> {
    const body: Record<string, unknown> = {
      model: req.model,
      messages: toOpenAiMessages(req),
      max_tokens: req.maxTokens,
      stream: true,
      stream_options: { include_usage: true },
    };
    if (req.tools.length) {
      body.tools = req.tools.map((t) => ({
        type: "function",
        function: { name: t.name, description: t.description, parameters: t.input_schema },
      }));
    }
    // The nearest equivalent this wire has to THINK-2. Vendors that do not
    // recognise it ignore it; a few reject it, which surfaces as a clear 400.
    if (req.thinking.kind === "adaptive") body.reasoning_effort = req.thinking.effort;

    let response: Response;
    try {
      response = await fetch(`${this.#base()}/chat/completions`, {
        method: "POST",
        headers: this.#headers(),
        body: JSON.stringify(body),
        signal: req.signal,
      });
    } catch (err) {
      if (req.signal.aborted) return;
      throw new ProviderError(
        `Could not reach ${this.label} at ${this.#settings.baseUrl}. ${err instanceof Error ? err.message : String(err)}. ` +
          `A local gateway must send permissive CORS headers to be reachable from a task pane.`,
        { retryable: true }
      );
    }

    if (!response.ok || !response.body) {
      const text = await response.text().catch(() => response.statusText);
      throw new ProviderError(`${this.label} returned ${response.status}: ${text.slice(0, 500)}`, {
        status: response.status,
        retryable: response.status === 429 || response.status >= 500,
        refusal: response.status === 400 && /refus|safety|policy|content/i.test(text),
      });
    }

    const usage: Usage = { input: 0, output: 0, cacheRead: 0, cacheWrite: 0 };
    let openToolIndex: number | null = null;
    let sawText = false;

    for await (const message of readSse(response.body, req.signal)) {
      if (message.data === "[DONE]") break;
      let chunk: Record<string, unknown>;
      try {
        chunk = JSON.parse(message.data) as Record<string, unknown>;
      } catch {
        continue;
      }

      const reportedUsage = chunk.usage as Record<string, number> | undefined;
      if (reportedUsage) {
        usage.input = reportedUsage.prompt_tokens ?? usage.input;
        usage.output = reportedUsage.completion_tokens ?? usage.output;
        const details = (chunk.usage as Record<string, unknown>).prompt_tokens_details as
          | Record<string, number>
          | undefined;
        usage.cacheRead = details?.cached_tokens ?? usage.cacheRead;
        yield { type: "usage", usage: { ...usage } };
      }

      const choice = (chunk.choices as Array<Record<string, unknown>> | undefined)?.[0];
      if (!choice) continue;
      const delta = choice.delta as Record<string, unknown> | undefined;

      const reasoning = delta?.reasoning_content ?? delta?.reasoning;
      if (typeof reasoning === "string" && reasoning) yield { type: "thinking_delta", text: reasoning };

      if (typeof delta?.content === "string" && delta.content) {
        if (!sawText) sawText = true;
        yield { type: "text_delta", text: delta.content };
      }

      for (const call of (delta?.tool_calls as Array<Record<string, unknown>> | undefined) ?? []) {
        const index = typeof call.index === "number" ? call.index : 0;
        const fn = call.function as { name?: string; arguments?: string } | undefined;
        if (openToolIndex !== index) {
          if (openToolIndex !== null) yield { type: "block_stop" };
          openToolIndex = index;
          yield { type: "tool_use_start", id: String(call.id ?? `call_${index}`), name: String(fn?.name ?? "") };
        }
        if (fn?.arguments) yield { type: "tool_input_delta", partial: fn.arguments };
      }

      if (typeof choice.finish_reason === "string" && choice.finish_reason) {
        if (openToolIndex !== null) {
          yield { type: "block_stop" };
          openToolIndex = null;
        }
        yield {
          type: "stop",
          reason: choice.finish_reason === "tool_calls" ? "tool_use" : String(choice.finish_reason),
        };
      }
    }

    if (openToolIndex !== null) yield { type: "block_stop" };
    yield { type: "usage", usage: { ...usage } };
  }

  async listModels(signal?: AbortSignal): Promise<ModelRecord[] | null> {
    try {
      const response = await fetch(`${this.#base()}/models`, { headers: this.#headers(), signal });
      if (!response.ok) return null;
      const payload = (await response.json()) as { data?: unknown; models?: unknown };
      const list = Array.isArray(payload.data) ? payload.data : Array.isArray(payload.models) ? payload.models : null;
      if (!list) return null;
      const records = list
        .map((entry) => parseModelRecord(entry as Record<string, unknown>))
        .filter((m): m is ModelRecord => m !== null);
      return records.length ? records : null;
    } catch {
      return null;
    }
  }
}
