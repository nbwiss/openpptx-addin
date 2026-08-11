/**
 * AGENT-4: keep long sessions running instead of failing at the context limit.
 *
 * Compaction here is deterministic and local — no extra model call. A
 * summarisation round trip is the obvious alternative, but it can itself fail,
 * costs a turn's latency at exactly the moment the user is deepest into a
 * task, and would need its own context budget. Truncating what actually
 * dominates a deck-building transcript (tool results and stale thinking) gets
 * most of the benefit with none of that.
 */
import { estimateTokens } from "../lib/util.ts";
import type { ContentBlock, Message, TextBlock, ToolSchema } from "../providers/types.ts";

/** Recent turns are left alone; only history behind this window is compacted. */
const KEEP_RECENT_MESSAGES = 8;
const TRUNCATED_RESULT_CHARS = 400;

export function estimateRequestTokens(system: TextBlock[], messages: Message[], tools: ToolSchema[]): number {
  let total = 0;
  for (const block of system) total += estimateTokens(block.text);
  for (const tool of tools) {
    total += estimateTokens(tool.name + tool.description) + estimateTokens(JSON.stringify(tool.input_schema));
  }
  for (const message of messages) total += estimateMessage(message);
  return total;
}

function estimateMessage(message: Message): number {
  let total = 4;
  for (const block of message.content) {
    switch (block.type) {
      case "text":
        total += estimateTokens(block.text);
        break;
      case "thinking":
        total += estimateTokens(block.thinking);
        break;
      case "tool_use":
        total += estimateTokens(block.name) + estimateTokens(JSON.stringify(block.input));
        break;
      case "tool_result":
        total += estimateTokens(block.content);
        break;
      case "image":
        // Rough: a screenshot-sized image lands around here.
        total += 1500;
        break;
      case "redacted_thinking":
        total += 200;
        break;
    }
  }
  return total;
}

export interface CompactionResult {
  messages: Message[];
  /** Empty when nothing was changed. */
  note: string;
}

/**
 * Reduces the transcript until it fits the budget, in escalating passes.
 * Returns the original array untouched when it already fits.
 */
export function compact(messages: Message[], budgetTokens: number, currentTokens: number): CompactionResult {
  if (currentTokens <= budgetTokens || messages.length <= KEEP_RECENT_MESSAGES) {
    return { messages, note: "" };
  }

  const cutoff = messages.length - KEEP_RECENT_MESSAGES;
  const notes: string[] = [];

  // Pass 1: thinking from earlier turns is dead weight — it is never replayed
  // once a new user message has been appended.
  let working = messages.map((message, i) =>
    i >= cutoff ? message : { ...message, content: message.content.filter((b) => b.type !== "thinking") }
  );
  if (estimateRequestTokensForMessages(working) > budgetTokens) {
    notes.push("earlier reasoning dropped");

    // Pass 2: old tool results keep their shape but lose their bulk.
    working = working.map((message, i) =>
      i >= cutoff
        ? message
        : { ...message, content: message.content.map((b) => truncateResult(b)) }
    );
  }

  // Pass 3: drop whole exchanges from the front, oldest first, always keeping
  // the opening user message so the task's framing survives.
  let dropped = 0;
  while (estimateRequestTokensForMessages(working) > budgetTokens && working.length > KEEP_RECENT_MESSAGES + 1) {
    working.splice(1, 1);
    dropped++;
  }

  if (dropped) notes.push(`${dropped} earlier ${dropped === 1 ? "message" : "messages"} removed`);
  else if (notes.length) notes.push("older tool results shortened");

  return {
    messages: working,
    note: notes.length ? `Context was compacted to fit the model's window: ${notes.join(", ")}.` : "",
  };
}

function truncateResult(block: ContentBlock): ContentBlock {
  if (block.type !== "tool_result" || block.content.length <= TRUNCATED_RESULT_CHARS) return block;
  return {
    ...block,
    content: `${block.content.slice(0, TRUNCATED_RESULT_CHARS)}\n…[${block.content.length - TRUNCATED_RESULT_CHARS} characters trimmed to save context]`,
  };
}

function estimateRequestTokensForMessages(messages: Message[]): number {
  return messages.reduce((sum, m) => sum + estimateMessage(m), 0);
}
