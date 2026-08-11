/**
 * The multi-turn tool loop (AGENT-1).
 *
 * One turn is: stream a response, run whatever tools it asked for, feed the
 * results back, repeat until the model stops asking. Writes are gated
 * (TOOL-6/TOOL-7) and snapshotted (TOOL-5) inside the loop rather than at the
 * edges, so a tool call that the user declines costs nothing and the model
 * learns about the refusal in the same turn.
 */
import { store } from "../lib/store.ts";
import type { Effort } from "../lib/store.ts";
import { errorMessage, sleep, uid } from "../lib/util.ts";
import { clientFor, connectorToolName, enabledConnectorTools, parseConnectorToolName } from "../mcp/client.ts";
import type { McpTool } from "../mcp/client.ts";
import type { TemplateCatalog } from "../ppt/catalog.ts";
import { capture, markApplied, noteCreatedSlides } from "../ppt/snapshot.ts";
import { capabilities } from "../ppt/caps.ts";
import { findTool, POWERPOINT_TOOLS } from "../ppt/tools.ts";
import type { ToolContext } from "../ppt/tools.ts";
import { createProvider } from "../providers/index.ts";
import { activeModelRecord, checkContext, costOf, EFFORT_DEFAULTS, type TurnCost } from "../providers/models.ts";
import { ProviderError } from "../providers/types.ts";
import type {
  ContentBlock,
  Message,
  ModelRecord,
  StreamEvent,
  TextBlock,
  ThinkingConfig,
  ToolSchema,
  ToolUseBlock,
  Usage,
} from "../providers/types.ts";
import type { SelectionSnapshot } from "../ppt/selection.ts";
import type { Skill } from "../skills/store.ts";
import { compact, estimateRequestTokens } from "./compact.ts";
import { buildSystemPrompt } from "./system.ts";

const MAX_ITERATIONS = 40;
const MAX_THUMBNAILS_PER_TURN = 30;

export interface ToolCallView {
  id: string;
  name: string;
  /** UI-3: the one-line plain-language row. */
  summary: string;
  input: Record<string, unknown>;
  status: "running" | "ok" | "error" | "declined";
  result?: string;
  details?: unknown;
  /** TOOL-5 / UI-4: set for writes, wires the card's Revert button. */
  snapshotId?: string;
  thumbnailBefore?: string | null;
  thumbnailAfter?: string | null;
  connector?: string;
}

export interface ConfirmRequest {
  toolName: string;
  summary: string;
  /** TOOL-6: true means auto-accept does not apply. */
  destructive: boolean;
  input: Record<string, unknown>;
  connector?: string;
  /** UI-4: the affected slide as it stands before the change. */
  thumbnail?: string | null;
}

export interface AgentHost {
  onText(delta: string): void;
  onThinkingDelta(delta: string): void;
  onThinkingEnd(info: { durationMs: number; charCount: number }): void;
  onToolStart(view: ToolCallView): void;
  onToolUpdate(view: ToolCallView): void;
  onUsage(usage: Usage, cost: TurnCost, modelId: string): void;
  onNotice(text: string): void;
  confirm(request: ConfirmRequest): Promise<boolean>;
}

export interface TurnOptions {
  /** Full history, ending with the new user message. */
  messages: Message[];
  catalog: TemplateCatalog | null;
  skills: Skill[];
  selection: SelectionSnapshot | null;
  /**
   * What the user actually typed. The last message's blocks also carry
   * attachment bodies and the selection payload, which would skew the effort
   * heuristic badly.
   */
  userText: string;
  /** TOOL-7: session-level, resets each session, never covers destructive ops. */
  autoAccept: boolean;
  /** Overrides the heuristic when the user has picked an effort explicitly. */
  effort?: Effort;
  host: AgentHost;
  signal: AbortSignal;
}

export interface TurnResult {
  messages: Message[];
  usage: Usage;
  stopReason: string;
  toolCalls: ToolCallView[];
  modelId: string;
  effort: Effort;
}

/* --------------------------------------------------------------- effort */

/**
 * THINK-5: high for deck generation, medium for a single-slide edit, low for a
 * question. Effort governs total spend including how many tool calls the model
 * is willing to make, so low badly under-explores a deck.
 *
 * These are estimates. Every turn logs its classification (see `logEffort`)
 * so the thresholds can be revisited against real transcripts.
 */
export function chooseEffort(text: string, selection: SelectionSnapshot | null): { effort: Effort; why: string } {
  const t = text.toLowerCase();

  const deckSignals =
    /\b(deck|presentation|slides?\s+(?:about|on|for)|build|generate|create|draft|outline|storyline)\b/.test(t) &&
    /\b(deck|presentation|\d+\s+slides?|slides)\b/.test(t);
  const multiSlide = /\b(\d+)\s+slides?\b/.exec(t);
  if (deckSignals || (multiSlide && Number(multiSlide[1]) > 1)) {
    return { effort: EFFORT_DEFAULTS.deckGeneration, why: "deck generation" };
  }

  const writes = /\b(add|change|edit|update|fix|rewrite|move|delete|replace|make|set|insert|reformat|tighten)\b/.test(t);
  if (writes || selection) return { effort: EFFORT_DEFAULTS.slideEdit, why: "single-slide edit" };

  return { effort: EFFORT_DEFAULTS.question, why: "question, no writes expected" };
}

function logEffort(entry: Record<string, unknown>): void {
  // Deliberately console-only: KEY-7 forbids sending telemetry anywhere.
  console.info("[openpptx] effort", entry);
}

function thinkingFor(model: ModelRecord | null, effort: Effort, maxTokens: number): ThinkingConfig {
  if (!model || model.synthetic || !model.capabilitiesKnown) {
    // THINK-3: legacy path, floor of 1024, kept below max_tokens.
    const budget = Math.max(1024, Math.min(store.settings.thinkingBudget, maxTokens - 1));
    return { kind: "budget", budgetTokens: budget };
  }
  // THINK-1: adaptive and fixed budgets are not interchangeable; prefer
  // adaptive where the model offers it.
  if (model.thinkingTypes.includes("adaptive")) return { kind: "adaptive", effort };
  if (model.thinkingTypes.includes("enabled")) {
    return { kind: "budget", budgetTokens: Math.max(1024, Math.min(store.settings.thinkingBudget, maxTokens - 1)) };
  }
  return { kind: "off" };
}

/* ----------------------------------------------------------------- tools */

function powerPointSchemas(): ToolSchema[] {
  return POWERPOINT_TOOLS.map((tool) => ({
    name: tool.name,
    description: tool.description,
    input_schema: tool.input_schema,
  }));
}

function connectorSchemas(tools: McpTool[]): ToolSchema[] {
  return tools.map((tool) => ({
    name: connectorToolName(tool),
    description: `[${tool.serverName} connector] ${tool.description}`,
    input_schema: tool.inputSchema,
  }));
}

/* ------------------------------------------------------------ accumulation */

interface Accumulator {
  blocks: ContentBlock[];
  open: { kind: "text" | "thinking" | "tool"; index: number } | null;
  jsonBuffer: string;
  thinkingStart: number;
  thinkingChars: number;
}

function closeOpen(acc: Accumulator, host: AgentHost): void {
  if (!acc.open) return;
  if (acc.open.kind === "tool") {
    const block = acc.blocks[acc.open.index] as ToolUseBlock;
    try {
      block.input = acc.jsonBuffer.trim() ? (JSON.parse(acc.jsonBuffer) as Record<string, unknown>) : {};
    } catch {
      block.input = { __parse_error: acc.jsonBuffer };
    }
    acc.jsonBuffer = "";
  } else if (acc.open.kind === "thinking") {
    host.onThinkingEnd({ durationMs: Date.now() - acc.thinkingStart, charCount: acc.thinkingChars });
  }
  acc.open = null;
}

function applyEvent(event: StreamEvent, acc: Accumulator, host: AgentHost): void {
  switch (event.type) {
    case "text_delta": {
      if (acc.open?.kind !== "text") {
        closeOpen(acc, host);
        acc.blocks.push({ type: "text", text: "" });
        acc.open = { kind: "text", index: acc.blocks.length - 1 };
      }
      (acc.blocks[acc.open.index] as TextBlock).text += event.text;
      host.onText(event.text);
      break;
    }
    case "thinking_delta": {
      if (acc.open?.kind !== "thinking") {
        closeOpen(acc, host);
        acc.blocks.push({ type: "thinking", thinking: "" });
        acc.open = { kind: "thinking", index: acc.blocks.length - 1 };
        acc.thinkingStart = Date.now();
        acc.thinkingChars = 0;
      }
      const block = acc.blocks[acc.open.index] as { thinking: string };
      block.thinking += event.text;
      acc.thinkingChars += event.text.length;
      host.onThinkingDelta(event.text);
      break;
    }
    case "thinking_signature": {
      if (acc.open?.kind === "thinking") {
        (acc.blocks[acc.open.index] as { signature?: string }).signature = event.signature;
      }
      break;
    }
    case "tool_use_start": {
      closeOpen(acc, host);
      acc.blocks.push({ type: "tool_use", id: event.id, name: event.name, input: {} });
      acc.open = { kind: "tool", index: acc.blocks.length - 1 };
      acc.jsonBuffer = "";
      break;
    }
    case "tool_input_delta":
      acc.jsonBuffer += event.partial;
      break;
    case "block_stop":
      closeOpen(acc, host);
      break;
    default:
      break;
  }
}

/* ------------------------------------------------------------------- turn */

export async function runTurn(opts: TurnOptions): Promise<TurnResult> {
  const { host, signal } = opts;
  const model = await activeModelRecord();
  const modelId = store.activeModel;
  if (!modelId) throw new Error("No model is selected. Open Settings and pick one.");

  const chosen = opts.effort
    ? { effort: opts.effort, why: "user override" }
    : chooseEffort(opts.userText, opts.selection);
  logEffort({
    effort: chosen.effort,
    reason: chosen.why,
    model: modelId,
    hasSelection: Boolean(opts.selection),
    at: new Date().toISOString(),
  });

  const connectorTools = await enabledConnectorTools(signal).catch(() => [] as McpTool[]);
  const tools = [...powerPointSchemas(), ...connectorSchemas(connectorTools)];
  const system = buildSystemPrompt({
    catalog: opts.catalog,
    skills: opts.skills,
    hasSelection: Boolean(opts.selection),
  });

  const maxTokens = Math.min(model?.maxOutputTokens ?? 8192, 32000);
  const thinking = thinkingFor(model, chosen.effort, maxTokens);

  let messages = opts.messages;
  const usage: Usage = { input: 0, output: 0, cacheRead: 0, cacheWrite: 0 };
  const toolCalls: ToolCallView[] = [];
  const turnId = uid("turn_");
  let stopReason = "end_turn";
  let usedFallback = false;
  let thumbnailBudget = MAX_THUMBNAILS_PER_TURN;
  let activeModelId = modelId;

  for (let iteration = 0; iteration < MAX_ITERATIONS; iteration++) {
    if (signal.aborted) {
      stopReason = "cancelled";
      break;
    }

    // AGENT-4 + MODEL-5: compact first, then refuse only if it still will not fit.
    let estimated = estimateRequestTokens(system, messages, tools);
    const limit = model?.maxInputTokens ?? null;
    if (limit !== null && estimated > limit * 0.9) {
      const result = compact(messages, Math.floor(limit * 0.75), estimated);
      if (result.note) {
        messages = result.messages;
        host.onNotice(result.note);
        estimated = estimateRequestTokens(system, messages, tools);
      }
    }
    const check = checkContext(estimated, model);
    if (!check.ok) throw new Error(check.message!);

    const stream = await openStream({
      model: activeModelId,
      system,
      messages,
      tools,
      maxTokens,
      thinking,
      signal,
      host,
      onFallback: (next) => {
        activeModelId = next;
        usedFallback = true;
      },
      allowFallback: !usedFallback,
    });

    const acc: Accumulator = {
      blocks: [],
      open: null,
      jsonBuffer: "",
      thinkingStart: Date.now(),
      thinkingChars: 0,
    };
    let iterationStop = "end_turn";
    let streamError: string | null = null;

    for await (const event of stream) {
      if (event.type === "usage") {
        usage.input += event.usage.input;
        usage.output += event.usage.output;
        usage.cacheRead += event.usage.cacheRead;
        usage.cacheWrite += event.usage.cacheWrite;
        host.onUsage({ ...usage }, costOf(usage, activeModelId, model), activeModelId);
        continue;
      }
      if (event.type === "stop") {
        iterationStop = event.reason;
        continue;
      }
      if (event.type === "error") {
        streamError = event.message;
        continue;
      }
      applyEvent(event, acc, host);
    }
    closeOpen(acc, host);

    if (signal.aborted) {
      if (acc.blocks.length) messages = [...messages, { role: "assistant", content: acc.blocks }];
      stopReason = "cancelled";
      break;
    }
    if (streamError) throw new ProviderError(streamError);

    if (acc.blocks.length === 0) {
      stopReason = iterationStop;
      break;
    }

    messages = [...messages, { role: "assistant", content: acc.blocks }];
    const requested = acc.blocks.filter((b): b is ToolUseBlock => b.type === "tool_use");

    if (requested.length === 0) {
      stopReason = iterationStop;
      break;
    }

    const results: ContentBlock[] = [];
    for (const call of requested) {
      if (signal.aborted) break;
      const outcome = await executeToolCall({
        call,
        turnId,
        catalog: opts.catalog,
        autoAccept: opts.autoAccept,
        connectorTools,
        host,
        signal,
        allowThumbnail: thumbnailBudget > 0,
      });
      if (outcome.usedThumbnail) thumbnailBudget--;
      toolCalls.push(outcome.view);
      results.push({
        type: "tool_result",
        tool_use_id: call.id,
        content: outcome.content,
        ...(outcome.isError ? { is_error: true } : {}),
      });
    }

    messages = [...messages, { role: "user", content: results }];

    if (signal.aborted) {
      stopReason = "cancelled";
      break;
    }
    if (iteration === MAX_ITERATIONS - 1) {
      stopReason = "max_iterations";
      host.onNotice(
        `Stopped after ${MAX_ITERATIONS} tool rounds. Send another message to continue from where this left off.`
      );
    }
  }

  return { messages, usage, stopReason, toolCalls, modelId: activeModelId, effort: chosen.effort };
}

/* --------------------------------------------------------------- transport */

interface StreamOptions {
  model: string;
  system: TextBlock[];
  messages: Message[];
  tools: ToolSchema[];
  maxTokens: number;
  thinking: ThinkingConfig;
  signal: AbortSignal;
  host: AgentHost;
  allowFallback: boolean;
  onFallback(model: string): void;
}

/**
 * SET-5: one retry on a transient failure, then one retry on the fallback
 * model for a refusal or a hard failure. Anything past that surfaces, because
 * silently cycling models hides a real problem from the user.
 */
async function openStream(opts: StreamOptions): Promise<AsyncGenerator<StreamEvent>> {
  const attempt = (model: string) =>
    createProvider().stream({
      model,
      system: opts.system,
      messages: opts.messages,
      tools: opts.tools,
      maxTokens: opts.maxTokens,
      thinking: opts.thinking,
      signal: opts.signal,
    });

  try {
    return await primeStream(attempt(opts.model));
  } catch (err) {
    if (opts.signal.aborted) throw err;
    const error = err instanceof ProviderError ? err : new ProviderError(errorMessage(err));

    if (error.retryable) {
      opts.host.onNotice(`${error.message} Retrying once.`);
      await sleep(1200);
      try {
        return await primeStream(attempt(opts.model));
      } catch (retryError) {
        if (opts.signal.aborted) throw retryError;
        return fallbackOrThrow(opts, retryError);
      }
    }

    return fallbackOrThrow(opts, error);
  }
}

async function fallbackOrThrow(opts: StreamOptions, err: unknown): Promise<AsyncGenerator<StreamEvent>> {
  const settings = store.settings;
  const fallback = settings.fallbackModel.trim();
  const error = err instanceof ProviderError ? err : new ProviderError(errorMessage(err));

  if (!opts.allowFallback || !settings.fallbackEnabled || !fallback || fallback === opts.model) {
    throw error;
  }

  opts.host.onNotice(
    `${error.refusal ? "The model declined that request" : "The request failed"}: ${error.message} — retrying on ${fallback}.`
  );
  opts.onFallback(fallback);
  return primeStream(
    createProvider().stream({
      model: fallback,
      system: opts.system,
      messages: opts.messages,
      tools: opts.tools,
      maxTokens: opts.maxTokens,
      thinking: opts.thinking,
      signal: opts.signal,
    })
  );
}

/**
 * Pulls the first event so connection errors surface here, where the fallback
 * logic can see them, rather than mid-iteration in the caller's for-await.
 */
async function primeStream(source: AsyncGenerator<StreamEvent>): Promise<AsyncGenerator<StreamEvent>> {
  const first = await source.next();
  async function* replay(): AsyncGenerator<StreamEvent> {
    if (!first.done) yield first.value;
    yield* source;
  }
  return replay();
}

/* ---------------------------------------------------------- tool execution */

interface ExecuteOptions {
  call: ToolUseBlock;
  turnId: string;
  catalog: TemplateCatalog | null;
  autoAccept: boolean;
  connectorTools: McpTool[];
  host: AgentHost;
  signal: AbortSignal;
  allowThumbnail: boolean;
}

async function executeToolCall(
  opts: ExecuteOptions
): Promise<{ view: ToolCallView; content: string; isError: boolean; usedThumbnail: boolean }> {
  const { call, host } = opts;
  const connector = opts.connectorTools.find((t) => connectorToolName(t) === call.name);
  const tool = connector ? undefined : findTool(call.name);

  if (!tool && !connector) {
    const view: ToolCallView = {
      id: call.id,
      name: call.name,
      summary: `Unknown tool: ${call.name}`,
      input: call.input,
      status: "error",
      result: `There is no tool called "${call.name}".`,
    };
    host.onToolStart(view);
    host.onToolUpdate(view);
    return { view, content: view.result!, isError: true, usedThumbnail: false };
  }

  const write = connector ? connector.writes : tool!.write;
  const destructive = connector ? false : Boolean(tool!.destructive);
  const summary = connector
    ? `${connector.serverName}: ${connector.name}`
    : tool!.summarize(call.input);

  const view: ToolCallView = {
    id: call.id,
    name: call.name,
    summary,
    input: call.input,
    status: "running",
    connector: connector?.serverName,
  };
  host.onToolStart(view);

  // TOOL-5: snapshot before the write — and before the confirmation prompt, so
  // the preview card can show the user what they are about to change.
  let affected: string[] = [];
  let usedThumbnail = false;
  if (write && !connector) {
    try {
      affected = (await tool!.affects?.(call.input)) ?? [];
    } catch {
      affected = [];
    }
    const snapshot = await capture(affected, opts.turnId, summary);
    view.snapshotId = snapshot.id;
    view.thumbnailBefore = snapshot.thumbnail;
    host.onToolUpdate(view);
  }

  // TOOL-6 / TOOL-7: destructive always asks; ordinary writes ask unless the
  // user turned auto-accept on for this session. Connector writes route
  // through the same gate (CONN-4).
  const needsConfirm = destructive || (write && !opts.autoAccept);
  if (needsConfirm) {
    const approved = await host.confirm({
      toolName: call.name,
      summary,
      destructive,
      input: call.input,
      connector: connector?.serverName,
      thumbnail: view.thumbnailBefore,
    });
    if (!approved) {
      view.status = "declined";
      view.result = "The user declined this action.";
      host.onToolUpdate(view);
      return {
        view,
        content: "The user declined this action. Do not retry it; ask what they would prefer instead.",
        isError: false,
        usedThumbnail: false,
      };
    }
  }

  const created: string[] = [];
  const context: ToolContext = {
    turnId: opts.turnId,
    catalog: opts.catalog,
    onSlidesCreated: (ids) => created.push(...ids),
  };

  try {
    const result = connector
      ? { content: await clientFor(serverConfigFor(connector))!.callTool(connector.name, call.input, opts.signal) }
      : await tool!.run(call.input, context);

    view.status = "ok";
    view.result = result.content;
    view.details = "details" in result ? result.details : undefined;

    if (view.snapshotId) {
      if (created.length) await noteCreatedSlides(view.snapshotId, created);
      await markApplied(view.snapshotId);
    }

    // UI-4: an "after" thumbnail makes the preview card show the result, not
    // just what it replaced. Treated as an aid — getImageAsBase64 renders
    // differently on Windows and Mac and is never the record of what changed.
    if (opts.allowThumbnail && capabilities().thumbnails) {
      const target = created[0] ?? affected[0];
      if (target) {
        view.thumbnailAfter = await thumbnailOf(target);
        usedThumbnail = true;
      }
    }

    host.onToolUpdate(view);
    return { view, content: result.content, isError: false, usedThumbnail };
  } catch (err) {
    const message = errorMessage(err);
    view.status = "error";
    view.result = message;
    host.onToolUpdate(view);
    return { view, content: `Tool error: ${message}`, isError: true, usedThumbnail };
  }
}

function serverConfigFor(tool: McpTool) {
  const config = store.settings.mcpServers.find((s) => s.id === tool.serverId);
  if (!config) throw new Error(`The "${tool.serverName}" connector is no longer configured.`);
  return config;
}

async function thumbnailOf(slideId: string): Promise<string | null> {
  try {
    return await PowerPoint.run(async (context) => {
      const image = context.presentation.slides.getItem(slideId).getImageAsBase64({ width: 320 });
      await context.sync();
      return image.value;
    });
  } catch {
    return null;
  }
}
