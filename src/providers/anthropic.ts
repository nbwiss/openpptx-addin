/**
 * The Anthropic Messages wire, and the three gateways that speak it:
 * Anthropic direct, Amazon Bedrock, Google Vertex, and Azure AI Foundry.
 *
 * They differ only in how the request is addressed and authenticated, and — for
 * Bedrock — in how the stream is framed. The body and the event vocabulary are
 * identical, so one parser serves all four.
 */
import type { Effort, ProviderId, Secrets, Settings } from "../lib/store.ts";
import { readEventStream, unwrapBedrockFrame } from "./eventstream.ts";
import { signRequest } from "./sigv4.ts";
import { readSse } from "./sse.ts";
import { ProviderError } from "./types.ts";
import type { CompletionRequest, ModelRecord, Provider, StreamEvent, Usage } from "./types.ts";

const ANTHROPIC_VERSION = "2023-06-01";
const BEDROCK_VERSION = "bedrock-2023-05-31";
const VERTEX_VERSION = "vertex-2023-10-16";

/** THINK-4: the tool loop wants thinking interleaved with tool calls. */
const INTERLEAVED_BETA = "interleaved-thinking-2025-05-14";
/** THINK-2: required for effort on the adaptive path. */
const EFFORT_BETA = "effort-2025-11-24";

type Wire = "anthropic" | "bedrock" | "vertex" | "foundry";

interface WireConfig {
  wire: Wire;
  id: ProviderId;
  label: string;
}

const WIRES: Record<Exclude<ProviderId, "openai" | "gateway">, WireConfig> = {
  anthropic: { wire: "anthropic", id: "anthropic", label: "Anthropic" },
  bedrock: { wire: "bedrock", id: "bedrock", label: "Amazon Bedrock" },
  vertex: { wire: "vertex", id: "vertex", label: "Google Vertex AI" },
  foundry: { wire: "foundry", id: "foundry", label: "Azure AI Foundry" },
};

/* --------------------------------------------------------------- request */

function buildBody(req: CompletionRequest, wire: Wire, cacheable: boolean): Record<string, unknown> {
  const system = req.system.map((block, i) => ({
    type: "text" as const,
    text: block.text,
    // KEY-5 / THINK-7: cache the whole system prefix. Marking only the final
    // block caches everything before it too.
    ...(cacheable && i === req.system.length - 1 ? { cache_control: { type: "ephemeral" as const } } : {}),
  }));

  const tools = req.tools.map((tool, i) => ({
    name: tool.name,
    description: tool.description,
    input_schema: tool.input_schema,
    ...(cacheable && i === req.tools.length - 1 ? { cache_control: { type: "ephemeral" as const } } : {}),
  }));

  const body: Record<string, unknown> = {
    max_tokens: req.maxTokens,
    system,
    messages: req.messages,
    stream: true,
  };
  if (tools.length) body.tools = tools;

  // Bedrock and Vertex carry the model in the URL and a version in the body.
  if (wire === "bedrock") body.anthropic_version = BEDROCK_VERSION;
  else if (wire === "vertex") body.anthropic_version = VERTEX_VERSION;
  else body.model = req.model;

  switch (req.thinking.kind) {
    case "adaptive":
      // THINK-1/THINK-2: adaptive and fixed budgets are not interchangeable.
      body.thinking = { type: "adaptive" };
      body.output_config = { effort: req.thinking.effort };
      break;
    case "budget":
      // THINK-3: the floor is 1024 and the budget must sit below max_tokens.
      body.thinking = {
        type: "enabled",
        budget_tokens: Math.max(1024, Math.min(req.thinking.budgetTokens, req.maxTokens - 1)),
      };
      break;
    case "off":
      break;
  }

  // THINK-6: sampling knobs, prefill and forced tool choice are all invalid
  // alongside thinking. Nothing sets them today; the guard is here so that
  // adding a temperature control later cannot silently break thinking.
  if (req.thinking.kind !== "off") {
    delete body.temperature;
    delete body.top_p;
    delete body.top_k;
    delete body.tool_choice;
  }

  return body;
}

function betaHeaders(req: CompletionRequest): string[] {
  const betas = [INTERLEAVED_BETA];
  if (req.thinking.kind === "adaptive") betas.push(EFFORT_BETA);
  return betas;
}

/* ---------------------------------------------------------------- parsing */

interface ParserState {
  usage: Usage;
}

/** Translates one Anthropic streaming event into zero or more internal events. */
function translate(event: Record<string, unknown>, state: ParserState): StreamEvent[] {
  const type = String(event.type ?? "");

  switch (type) {
    case "message_start": {
      const message = event.message as { model?: string; usage?: Record<string, number> } | undefined;
      const usage = message?.usage;
      if (usage) {
        state.usage.input = usage.input_tokens ?? 0;
        state.usage.cacheRead = usage.cache_read_input_tokens ?? 0;
        state.usage.cacheWrite = usage.cache_creation_input_tokens ?? 0;
      }
      return [{ type: "message_start", model: message?.model }];
    }

    case "content_block_start": {
      const block = event.content_block as { type?: string; id?: string; name?: string } | undefined;
      if (block?.type === "tool_use") {
        return [{ type: "tool_use_start", id: String(block.id ?? ""), name: String(block.name ?? "") }];
      }
      return [];
    }

    case "content_block_delta": {
      const delta = event.delta as Record<string, unknown> | undefined;
      switch (String(delta?.type ?? "")) {
        case "text_delta":
          return [{ type: "text_delta", text: String(delta?.text ?? "") }];
        case "thinking_delta":
          return [{ type: "thinking_delta", text: String(delta?.thinking ?? "") }];
        case "signature_delta":
          return [{ type: "thinking_signature", signature: String(delta?.signature ?? "") }];
        case "input_json_delta":
          return [{ type: "tool_input_delta", partial: String(delta?.partial_json ?? "") }];
        default:
          return [];
      }
    }

    case "content_block_stop":
      return [{ type: "block_stop" }];

    case "message_delta": {
      const usage = event.usage as Record<string, number> | undefined;
      if (usage?.output_tokens !== undefined) state.usage.output = usage.output_tokens;
      const delta = event.delta as { stop_reason?: string } | undefined;
      const out: StreamEvent[] = [{ type: "usage", usage: { ...state.usage } }];
      if (delta?.stop_reason) out.push({ type: "stop", reason: delta.stop_reason });
      return out;
    }

    case "message_stop":
      return [{ type: "usage", usage: { ...state.usage } }];

    case "error": {
      const error = event.error as { type?: string; message?: string } | undefined;
      const kind = String(error?.type ?? "error");
      return [
        {
          type: "error",
          message: String(error?.message ?? "The provider returned an error."),
          retryable: kind === "overloaded_error" || kind === "api_error" || kind === "rate_limit_error",
        },
      ];
    }

    default:
      return [];
  }
}

/* -------------------------------------------------------------- addressing */

interface Endpoint {
  url: string;
  headers: Record<string, string>;
}

function trimBase(url: string): string {
  return url.replace(/\/+$/, "");
}

async function resolveEndpoint(
  wire: Wire,
  settings: Settings,
  secrets: Secrets,
  model: string,
  body: string,
  betas: string[]
): Promise<Endpoint> {
  switch (wire) {
    case "anthropic": {
      if (!secrets.apiKey) throw new ProviderError("No Anthropic API key is set. Add one in Settings → Provider.");
      return {
        url: `${trimBase(settings.baseUrl || "https://api.anthropic.com")}/v1/messages`,
        headers: {
          "content-type": "application/json",
          "x-api-key": secrets.apiKey,
          "anthropic-version": ANTHROPIC_VERSION,
          // KEY-2: without this header the browser request is refused outright.
          "anthropic-dangerous-direct-browser-access": "true",
          ...(betas.length ? { "anthropic-beta": betas.join(",") } : {}),
        },
      };
    }

    case "bedrock": {
      if (!secrets.awsAccessKeyId || !secrets.awsSecretAccessKey) {
        throw new ProviderError("Bedrock needs an AWS access key id and secret. Add them in Settings → Provider.");
      }
      const region = settings.awsRegion || "us-east-1";
      const signed = await signRequest({
        region,
        service: "bedrock",
        host: `bedrock-runtime.${region}.amazonaws.com`,
        pathSegments: ["model", model, "invoke-with-response-stream"],
        body,
        credentials: {
          accessKeyId: secrets.awsAccessKeyId,
          secretAccessKey: secrets.awsSecretAccessKey,
          sessionToken: secrets.awsSessionToken || undefined,
        },
        headers: {
          "content-type": "application/json",
          accept: "application/vnd.amazon.eventstream",
          ...(betas.length ? { "anthropic-beta": betas.join(",") } : {}),
        },
      });
      return signed;
    }

    case "vertex": {
      if (!secrets.gcpAccessToken) {
        throw new ProviderError(
          "Vertex needs an OAuth access token. Run `gcloud auth print-access-token` and paste the result in Settings → Provider."
        );
      }
      if (!settings.gcpProject) throw new ProviderError("Set your Google Cloud project id in Settings → Provider.");
      const region = settings.gcpRegion || "us-east5";
      const host = settings.baseUrl
        ? trimBase(settings.baseUrl)
        : `https://${region}-aiplatform.googleapis.com`;
      return {
        url:
          `${host}/v1/projects/${encodeURIComponent(settings.gcpProject)}/locations/${encodeURIComponent(region)}` +
          `/publishers/anthropic/models/${encodeURIComponent(model)}:streamRawPredict`,
        headers: {
          "content-type": "application/json",
          authorization: `Bearer ${secrets.gcpAccessToken}`,
          ...(betas.length ? { "anthropic-beta": betas.join(",") } : {}),
        },
      };
    }

    case "foundry": {
      if (!settings.baseUrl) {
        throw new ProviderError("Set your Azure AI Foundry endpoint URL in Settings → Provider.");
      }
      if (!secrets.apiKey) throw new ProviderError("Set your Azure AI Foundry key in Settings → Provider.");
      return {
        url: `${trimBase(settings.baseUrl)}/v1/messages`,
        headers: {
          "content-type": "application/json",
          "api-key": secrets.apiKey,
          authorization: `Bearer ${secrets.apiKey}`,
          "anthropic-version": ANTHROPIC_VERSION,
          ...(betas.length ? { "anthropic-beta": betas.join(",") } : {}),
        },
      };
    }
  }
}

/* ------------------------------------------------------------ model records */

const EFFORT_ORDER: Effort[] = ["low", "medium", "high"];

/**
 * MODEL-1/MODEL-2: read whatever the endpoint reports and keep it. Fields are
 * probed rather than required, because gateways and Bedrock-compatible proxies
 * return trimmed-down or entirely different shapes, and hardcoding a model
 * list is exactly what this is meant to avoid.
 */
export function parseModelRecord(raw: Record<string, unknown>): ModelRecord | null {
  const id = typeof raw.id === "string" ? raw.id : typeof raw.model === "string" ? raw.model : null;
  if (!id) return null;

  const caps = (raw.capabilities ?? raw) as Record<string, unknown>;
  const numberOf = (...keys: string[]): number | null => {
    for (const key of keys) {
      const v = caps[key] ?? raw[key];
      if (typeof v === "number" && Number.isFinite(v)) return v;
    }
    return null;
  };
  const boolOf = (...keys: string[]): boolean => {
    for (const key of keys) {
      const v = caps[key] ?? raw[key];
      if (typeof v === "boolean") return v;
    }
    return false;
  };
  const listOf = (...keys: string[]): string[] => {
    for (const key of keys) {
      const v = caps[key] ?? raw[key];
      if (Array.isArray(v)) return v.map(String);
      if (v && typeof v === "object") return Object.keys(v as object).filter((k) => (v as Record<string, unknown>)[k]);
    }
    return [];
  };

  const thinking = listOf("thinking_types", "supported_thinking_types", "thinking").filter(
    (t): t is "adaptive" | "enabled" => t === "adaptive" || t === "enabled"
  );
  const efforts = listOf("efforts", "supported_efforts", "effort_levels").filter((e): e is Effort =>
    EFFORT_ORDER.includes(e as Effort)
  );

  const maxInputTokens = numberOf("max_input_tokens", "context_window", "max_context_tokens");
  const maxOutputTokens = numberOf("max_tokens", "max_output_tokens");

  return {
    id,
    displayName: typeof raw.display_name === "string" ? raw.display_name : id,
    maxInputTokens,
    maxOutputTokens,
    supportsImages: boolOf("supports_images", "image_input", "vision"),
    supportsTools: boolOf("supports_tools", "tool_use") || true,
    thinkingTypes: thinking,
    efforts,
    // A list that carries only ids tells us nothing about thinking or limits.
    // Treating that silence as "no thinking support" would quietly turn
    // thinking off on the very endpoints that support it best.
    capabilitiesKnown:
      thinking.length > 0 || efforts.length > 0 || maxInputTokens !== null || maxOutputTokens !== null,
    inputPricePerMTok: numberOf("input_price_per_mtok", "input_cost_per_mtok"),
    outputPricePerMTok: numberOf("output_price_per_mtok", "output_cost_per_mtok"),
  };
}

/* ---------------------------------------------------------------- provider */

export class AnthropicWireProvider implements Provider {
  readonly id: ProviderId;
  readonly label: string;
  readonly supportsPromptCaching = true;
  readonly #wire: Wire;

  readonly #settings: Settings;
  readonly #secrets: Secrets;

  constructor(config: WireConfig, settings: Settings, secrets: Secrets) {
    this.id = config.id;
    this.label = config.label;
    this.#wire = config.wire;
    this.#settings = settings;
    this.#secrets = secrets;
  }

  async *stream(req: CompletionRequest): AsyncGenerator<StreamEvent> {
    const betas = betaHeaders(req);
    const body = JSON.stringify(buildBody(req, this.#wire, this.supportsPromptCaching));
    const endpoint = await resolveEndpoint(this.#wire, this.#settings, this.#secrets, req.model, body, betas);

    let response: Response;
    try {
      response = await fetch(endpoint.url, {
        method: "POST",
        headers: endpoint.headers,
        body,
        signal: req.signal,
      });
    } catch (err) {
      if (req.signal.aborted) return;
      throw new ProviderError(
        `Could not reach ${this.label}. ${describeNetworkFailure(err, this.#wire)}`,
        { retryable: true }
      );
    }

    if (!response.ok || !response.body) {
      throw await httpError(response, this.label);
    }

    const state: ParserState = { usage: { input: 0, output: 0, cacheRead: 0, cacheWrite: 0 } };

    if (this.#wire === "bedrock") {
      for await (const frame of readEventStream(response.body, req.signal)) {
        const event = unwrapBedrockFrame(frame);
        if (event) yield* translate(event, state);
      }
      return;
    }

    for await (const message of readSse(response.body, req.signal)) {
      if (message.data === "[DONE]") break;
      let event: Record<string, unknown>;
      try {
        event = JSON.parse(message.data) as Record<string, unknown>;
      } catch {
        continue;
      }
      // Some gateways put the type only in the SSE `event:` field.
      if (!event.type && message.event) event.type = message.event;
      yield* translate(event, state);
    }
  }

  async listModels(signal?: AbortSignal): Promise<ModelRecord[] | null> {
    // Bedrock and Vertex do not expose an Anthropic-shaped model list; their
    // model ids are account- and region-specific, so MODEL-2's editable field
    // is the right surface there.
    if (this.#wire === "bedrock" || this.#wire === "vertex") return null;

    const base =
      this.#wire === "foundry" ? trimBase(this.#settings.baseUrl) : trimBase(this.#settings.baseUrl || "https://api.anthropic.com");
    const headers: Record<string, string> =
      this.#wire === "foundry"
        ? { "api-key": this.#secrets.apiKey, authorization: `Bearer ${this.#secrets.apiKey}` }
        : {
            "x-api-key": this.#secrets.apiKey,
            "anthropic-version": ANTHROPIC_VERSION,
            "anthropic-dangerous-direct-browser-access": "true",
          };

    try {
      const response = await fetch(`${base}/v1/models?limit=100`, { headers, signal });
      if (!response.ok) return null;
      const payload = (await response.json()) as { data?: unknown };
      if (!Array.isArray(payload.data)) return null;
      const records = payload.data
        .map((entry) => parseModelRecord(entry as Record<string, unknown>))
        .filter((m): m is ModelRecord => m !== null);
      return records.length ? records : null;
    } catch {
      return null;
    }
  }
}

function describeNetworkFailure(err: unknown, wire: Wire): string {
  const message = err instanceof Error ? err.message : String(err);
  if (wire === "anthropic") {
    return (
      `${message}. If this is a CORS failure, confirm the request is being sent with ` +
      `anthropic-dangerous-direct-browser-access: true — browser calls without it are rejected.`
    );
  }
  return message;
}

async function httpError(response: Response, label: string): Promise<ProviderError> {
  let detail = "";
  let kind = "";
  try {
    const text = await response.text();
    try {
      const parsed = JSON.parse(text) as { error?: { message?: string; type?: string }; message?: string };
      detail = parsed.error?.message ?? parsed.message ?? text;
      kind = parsed.error?.type ?? "";
    } catch {
      detail = text;
    }
  } catch {
    detail = response.statusText;
  }

  const refusal = response.status === 400 && /refus|safety|policy|blocked/i.test(detail);
  return new ProviderError(`${label} returned ${response.status}: ${detail.slice(0, 500)}`, {
    status: response.status,
    retryable: response.status === 429 || response.status >= 500 || kind === "overloaded_error",
    refusal,
  });
}

export function createAnthropicWireProvider(
  id: Exclude<ProviderId, "openai" | "gateway">,
  settings: Settings,
  secrets: Secrets
): Provider {
  return new AnthropicWireProvider(WIRES[id], settings, secrets);
}
