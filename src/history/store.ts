/**
 * Chat history (HIST-1 … HIST-6).
 *
 * Whole threads are stored as single IndexedDB records. Nothing syncs, nothing
 * uploads, and the database is keyed to the pane's origin so it survives
 * add-in updates and reinstalls. That also means deletion is genuinely
 * unrecoverable — there is no server copy to restore from, which HIST-6
 * requires the UI to say out loud.
 */
import { idb } from "../lib/idb.ts";
import type { Effort } from "../lib/store.ts";
import { truncate, uid } from "../lib/util.ts";
import type { ToolCallView } from "../agent/loop.ts";
import type { SelectionSnapshot } from "../ppt/selection.ts";
import type { ContentBlock, Message, Usage } from "../providers/types.ts";

export interface StoredMessage {
  id: string;
  role: "user" | "assistant";
  /** Exactly what goes back to the model on resume. */
  content: ContentBlock[];
  /** What the user typed, before skill bodies and attachments were folded in. */
  displayText?: string;
  toolCalls?: ToolCallView[];
  /** SEL-6: the snapshot this turn was actually scoped to. */
  selection?: SelectionSnapshot | null;
  attachments?: Array<{ name: string; kind: string; bytes: number }>;
  notices?: string[];
  usage?: Usage;
  costUsd?: number | null;
  thinking?: { text: string; durationMs: number };
  createdAt: number;
}

export interface Chat {
  id: string;
  docKey: string;
  title: string;
  /** HIST-2: which presentation this chat belongs to. */
  presentationTitle: string;
  /** HIST-3: restored on resume, along with the thread. */
  model: string;
  effort: Effort;
  messages: StoredMessage[];
  createdAt: number;
  updatedAt: number;
}

export function newChat(docKey: string, presentationTitle: string, model: string, effort: Effort): Chat {
  const now = Date.now();
  return {
    id: uid("chat_"),
    docKey,
    title: "New chat",
    presentationTitle,
    model,
    effort,
    messages: [],
    createdAt: now,
    updatedAt: now,
  };
}

/** HIST-2: the title comes from the opening message. */
export function titleFrom(text: string): string {
  const cleaned = text.replace(/^\/\S+\s*/, "").replace(/\s+/g, " ").trim();
  return cleaned ? truncate(cleaned, 60) : "New chat";
}

export async function saveChat(chat: Chat): Promise<void> {
  if (chat.messages.length === 0) return; // never persist an untouched thread
  await idb.put("chats", { ...chat, updatedAt: Date.now() });
}

/** HIST-2: newest first, across every presentation. */
export async function listChats(limit = 200): Promise<Chat[]> {
  return idb.byIndexDesc<Chat>("chats", "updatedAt", limit);
}

export function getChat(id: string): Promise<Chat | undefined> {
  return idb.get<Chat>("chats", id);
}

export async function deleteChat(id: string): Promise<void> {
  await idb.delete("chats", id);
}

/** HIST-5/HIST-6: the caller must have confirmed; this does not ask. */
export async function deleteAllChats(): Promise<void> {
  await idb.clear("chats");
}

export function countChats(): Promise<number> {
  return idb.count("chats");
}

/** The model-facing view of a stored thread. */
export function toModelMessages(chat: Chat): Message[] {
  return chat.messages.map((m) => ({ role: m.role, content: m.content }));
}
