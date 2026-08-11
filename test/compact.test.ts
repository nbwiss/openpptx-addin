/**
 * AGENT-4: long sessions must degrade, not fail. These check that compaction
 * actually gets under budget and keeps the task's framing.
 */
import { strict as assert } from "node:assert";
import test from "node:test";
import { compact, estimateRequestTokens } from "../src/agent/compact.ts";
import type { Message } from "../src/providers/types.ts";

function transcript(rounds: number, resultChars = 4000): Message[] {
  const messages: Message[] = [
    { role: "user", content: [{ type: "text", text: "Build a 12-slide deck on European logistics costs." }] },
  ];
  for (let i = 0; i < rounds; i++) {
    messages.push({
      role: "assistant",
      content: [
        { type: "thinking", thinking: "z".repeat(2000) },
        { type: "text", text: `Working on slide ${i + 1}.` },
        { type: "tool_use", id: `t${i}`, name: "get_slide", input: { slide: i + 1 } },
      ],
    });
    messages.push({
      role: "user",
      content: [{ type: "tool_result", tool_use_id: `t${i}`, content: "x".repeat(resultChars) }],
    });
  }
  return messages;
}

const sizeOf = (messages: Message[]) => estimateRequestTokens([], messages, []);

test("a transcript that already fits is returned untouched", () => {
  const messages = transcript(2);
  const result = compact(messages, 1_000_000, sizeOf(messages));
  assert.equal(result.messages, messages);
  assert.equal(result.note, "");
});

test("compaction gets under the budget", () => {
  const messages = transcript(30);
  const before = sizeOf(messages);
  const budget = Math.floor(before / 4);

  const result = compact(messages, budget, before);
  assert.ok(sizeOf(result.messages) <= budget, "still over budget after compaction");
  assert.ok(result.note.length > 0, "a change should be reported to the user");
});

test("the opening message survives, because it frames the task", () => {
  const messages = transcript(40);
  const result = compact(messages, 500, sizeOf(messages));
  assert.deepEqual(result.messages[0], messages[0]);
});

test("recent turns keep their thinking, older ones lose it", () => {
  const messages = transcript(20);
  const result = compact(messages, Math.floor(sizeOf(messages) / 3), sizeOf(messages));

  const kept = result.messages.slice(-8);
  const older = result.messages.slice(1, -8);
  assert.ok(
    older.every((m) => m.content.every((b) => b.type !== "thinking")),
    "stale thinking should be dropped first"
  );
  assert.ok(
    kept.some((m) => m.content.some((b) => b.type === "thinking")),
    "the recent window should be left intact"
  );
});

test("token estimation counts every block kind", () => {
  const one = estimateRequestTokens(
    [{ type: "text", text: "system" }],
    [{ role: "user", content: [{ type: "text", text: "hello" }] }],
    []
  );
  const withTool = estimateRequestTokens(
    [{ type: "text", text: "system" }],
    [{ role: "user", content: [{ type: "text", text: "hello" }] }],
    [{ name: "t", description: "d", input_schema: { type: "object", properties: {} } }]
  );
  assert.ok(withTool > one, "tool schemas are part of the request");
});
