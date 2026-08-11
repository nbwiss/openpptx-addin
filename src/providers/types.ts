/**
 * One conversation shape, one stream shape, many wires (KEY-3).
 *
 * The internal representation is Anthropic-flavoured because that is the
 * richest of the supported protocols — thinking blocks, tool results and
 * cache control have no lossless equivalent in the OpenAI shape. Adapters
 * translate down when they must; nothing above this layer knows which
 * provider is in use.
 */
import type { Effort, ProviderId } from "../lib/store.ts";

export interface TextBlock {
  type: "text";
  text: string;
  cache_control?: { type: "ephemeral" };
}

export interface ThinkingBlock {
  type: "thinking";
  thinking: string;
  signature?: string;
}

export interface RedactedThinkingBlock {
  type: "redacted_thinking";
  data: string;
}

export interface ToolUseBlock {
  type: "tool_use";
  id: string;
  name: string;
  input: Record<string, unknown>;
}

export interface ToolResultBlock {
  type: "tool_result";
  tool_use_id: string;
  content: string;
  is_error?: boolean;
}

export interface ImageBlock {
  type: "image";
  source: { type: "base64"; media_type: string; data: string };
}

export type ContentBlock =
  | TextBlock
  | ThinkingBlock
  | RedactedThinkingBlock
  | ToolUseBlock
  | ToolResultBlock
  | ImageBlock;

export interface Message {
  role: "user" | "assistant";
  content: ContentBlock[];
}

export interface ToolSchema {
  name: string;
  description: string;
  input_schema: Record<string, unknown>;
  cache_control?: { type: "ephemeral" };
}

export type ThinkingConfig =
  | { kind: "off" }
  | { kind: "adaptive"; effort: Effort }
  | { kind: "budget"; budgetTokens: number };

export interface CompletionRequest {
  model: string;
  /** THINK-7: system blocks and tool definitions carry the cached prefix. */
  system: TextBlock[];
  messages: Message[];
  tools: ToolSchema[];
  maxTokens: number;
  thinking: ThinkingConfig;
  signal: AbortSignal;
}

export interface Usage {
  input: number;
  output: number;
  cacheRead: number;
  cacheWrite: number;
}

export type StreamEvent =
  | { type: "message_start"; model?: string }
  | { type: "text_delta"; text: string }
  | { type: "thinking_delta"; text: string }
  | { type: "thinking_signature"; signature: string }
  | { type: "tool_use_start"; id: string; name: string }
  | { type: "tool_input_delta"; partial: string }
  | { type: "block_stop" }
  | { type: "usage"; usage: Usage }
  | { type: "stop"; reason: string }
  | { type: "error"; message: string; status?: number; retryable: boolean };

/** MODEL-1: the capability record the settings UI is driven from. */
export interface ModelRecord {
  id: string;
  displayName: string;
  maxInputTokens: number | null;
  maxOutputTokens: number | null;
  supportsImages: boolean;
  supportsTools: boolean;
  /** Which thinking styles the model accepts. Empty means no thinking controls. */
  thinkingTypes: Array<"adaptive" | "enabled">;
  /**
   * Whether the endpoint described this model's capabilities at all. A models
   * list that returns only ids and display names leaves everything above
   * unknown — which is not the same as "unsupported", and must not silently
   * disable thinking.
   */
  capabilitiesKnown: boolean;
  /** Effort levels the model accepts on the adaptive path. */
  efforts: Effort[];
  /** Per-million-token prices, when the endpoint reports them. */
  inputPricePerMTok: number | null;
  outputPricePerMTok: number | null;
  /** True when synthesised from a user-typed id rather than an endpoint (MODEL-2). */
  synthetic?: boolean;
}

export interface Provider {
  id: ProviderId;
  /** Human label for the settings panel. */
  label: string;
  /** KEY-5: false for wires that do not honour cache_control. */
  supportsPromptCaching: boolean;
  stream(req: CompletionRequest): AsyncGenerator<StreamEvent>;
  /** MODEL-1. Returns null when the endpoint has no model list. */
  listModels(signal?: AbortSignal): Promise<ModelRecord[] | null>;
}

export class ProviderError extends Error {
  readonly status?: number;
  readonly retryable: boolean;
  /** SET-5: a refusal, as distinct from a transport failure. */
  readonly refusal: boolean;

  constructor(message: string, opts: { status?: number; retryable?: boolean; refusal?: boolean } = {}) {
    super(message);
    this.name = "ProviderError";
    this.status = opts.status;
    this.retryable = opts.retryable ?? false;
    this.refusal = opts.refusal ?? false;
  }
}

/** Message text with no tool calls or thinking — used for titles and compaction. */
export function plainText(blocks: ContentBlock[]): string {
  return blocks
    .filter((b): b is TextBlock => b.type === "text")
    .map((b) => b.text)
    .join("\n")
    .trim();
}
