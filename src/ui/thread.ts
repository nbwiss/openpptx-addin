/**
 * The message thread (UI-3, UI-4, UI-5, THINK-8).
 *
 * Tool calls collapse to one plain-language line and expand to raw arguments
 * and results. Writes get a preview card carrying the slide thumbnail, the
 * Apply gate, and — once applied — Revert wired to the snapshot from TOOL-5.
 */
import { ICONS, append, clear, el, icon } from "../lib/dom.ts";
import type { Child } from "../lib/dom.ts";
import { errorMessage, formatCost, formatCount, plural, relativeTime } from "../lib/util.ts";
import type { ConfirmRequest, ToolCallView } from "../agent/loop.ts";
import type { StoredMessage } from "../history/store.ts";
import { describeSelection } from "../ppt/selection.ts";
import { canRevert, getSnapshot, revert } from "../ppt/snapshot.ts";
import type { Skill } from "../skills/store.ts";
import { setMarkdown } from "./markdown.ts";
import { button, disclosure, pre } from "./primitives.ts";

export interface AssistantView {
  appendText(delta: string): void;
  thinkingDelta(delta: string): void;
  thinkingEnd(info: { durationMs: number; charCount: number }): void;
  toolStart(view: ToolCallView): void;
  toolUpdate(view: ToolCallView): void;
  /** TOOL-6: renders the gate inline and resolves when the user answers. */
  requestConfirm(request: ConfirmRequest & { thumbnail?: string | null }): Promise<boolean>;
  notice(text: string): void;
  error(text: string): void;
  finish(meta: { usage?: string; cost?: string; model?: string }): void;
  /** Everything streamed so far, for persisting the turn. */
  thinkingText(): string;
}

export class Thread {
  readonly root = el("div", { class: "thread", role: "log", "aria-label": "Conversation" });
  #atBottom = true;

  constructor() {
    this.root.addEventListener("scroll", () => {
      const distance = this.root.scrollHeight - this.root.scrollTop - this.root.clientHeight;
      this.#atBottom = distance < 48;
    });
  }

  clear(): void {
    clear(this.root);
  }

  scrollToBottom(force = false): void {
    if (!force && !this.#atBottom) return;
    this.root.scrollTop = this.root.scrollHeight;
  }

  /** SKILL-2: skill pills appear only while the thread is empty. */
  renderEmpty(skills: Skill[], onPick: (skill: Skill) => void, onManage: () => void): void {
    this.clear();
    const pills = el("div", { class: "pills" });
    for (const skill of skills.slice(0, 8)) {
      const pill = el("button", { class: "pill", type: "button", text: `/${skill.slug}`, title: skill.description });
      pill.addEventListener("click", () => onPick(skill));
      pills.appendChild(pill);
    }
    const manage = el("button", { class: "pill", type: "button", text: skills.length ? "Manage skills" : "Create a skill" });
    manage.addEventListener("click", onManage);
    pills.appendChild(manage);

    this.root.appendChild(
      el(
        "div",
        { class: "empty" },
        el("p", { class: "empty__title", text: "Build or edit this deck" }),
        el("p", {
          text:
            "Describe the deck you want, or select slides and ask for a change. " +
            "Everything runs against your own API key from this pane.",
        }),
        pills
      )
    );
  }

  addUserMessage(message: StoredMessage): void {
    const body = el("div", { class: "msg__body" });
    setMarkdown(body, message.displayText ?? "");

    const meta: Child[] = [];
    // SEL-6: the transcript records what the turn was actually scoped to.
    if (message.selection) meta.push(el("span", { text: describeSelection(message.selection) }));
    for (const attachment of message.attachments ?? []) {
      meta.push(el("span", { text: `${attachment.name}` }));
    }

    this.root.appendChild(
      el(
        "div",
        { class: "msg msg--user" },
        body,
        meta.length ? el("div", { class: "msg__meta" }, ...meta) : null
      )
    );
    this.scrollToBottom(true);
  }

  /** Replays a stored assistant turn when a chat is resumed (HIST-3). */
  addStoredAssistantMessage(message: StoredMessage): void {
    const view = this.beginAssistant();
    if (message.thinking?.text) {
      view.thinkingDelta(message.thinking.text);
      view.thinkingEnd({ durationMs: message.thinking.durationMs, charCount: message.thinking.text.length });
    }
    for (const call of message.toolCalls ?? []) {
      view.toolStart(call);
      view.toolUpdate(call);
    }
    const text = message.content
      .filter((b) => b.type === "text")
      .map((b) => (b.type === "text" ? b.text : ""))
      .join("");
    if (text) view.appendText(text);
    for (const notice of message.notices ?? []) view.notice(notice);
    view.finish({
      usage: message.usage ? `${formatCount(message.usage.input)} in · ${formatCount(message.usage.output)} out` : undefined,
      cost: message.costUsd !== null && message.costUsd !== undefined ? formatCost(message.costUsd) : undefined,
    });
  }

  beginAssistant(): AssistantView {
    const container = el("div", { class: "msg msg--assistant" });
    // UI-10: the streaming region announces itself without shouting every token.
    const textBody = el("div", { class: "msg__body", "aria-live": "polite", "aria-atomic": "false" });
    const metaRow = el("div", { class: "msg__meta hidden" });
    container.appendChild(textBody);
    this.root.appendChild(container);

    let markdownSource = "";
    let thinkingSource = "";
    let thinkingBlock: ReturnType<typeof disclosure> | null = null;
    const rows = new Map<string, { block: ReturnType<typeof disclosure>; card: HTMLElement | null }>();
    const caret = el("span", { class: "caret", "aria-hidden": "true" });

    const renderText = () => {
      setMarkdown(textBody, markdownSource);
      textBody.appendChild(caret);
      this.scrollToBottom();
    };

    /** Anything after the first token goes below the text, in arrival order. */
    const appendBelow = (node: Node) => {
      container.appendChild(node);
      this.scrollToBottom();
    };

    const view: AssistantView = {
      appendText: (delta) => {
        markdownSource += delta;
        // UI-5: token-level rendering, with the stop control always in the
        // composer and therefore always reachable without scrolling.
        renderText();
      },

      thinkingDelta: (delta) => {
        thinkingSource += delta;
        if (!thinkingBlock) {
          // THINK-8: collapsed, with duration and size, never auto-expanded.
          thinkingBlock = disclosure({ label: "Thinking…", status: "", body: [] });
          container.insertBefore(thinkingBlock.root, textBody);
        }
        thinkingBlock.setBody([el("span", { text: thinkingSource })]);
        this.scrollToBottom();
      },

      thinkingEnd: ({ durationMs, charCount }) => {
        if (!thinkingBlock) return;
        const seconds = Math.max(1, Math.round(durationMs / 1000));
        thinkingBlock.setLabel(`Thought for ${seconds}s`);
        thinkingBlock.setStatus(`~${formatCount(Math.ceil(charCount / 3.6))} tokens`);
      },

      toolStart: (call) => {
        const block = disclosure({
          label: call.summary,
          status: "running",
          body: [pre(JSON.stringify(call.input, null, 2))],
        });
        rows.set(call.id, { block, card: null });
        appendBelow(block.root);
      },

      toolUpdate: (call) => {
        const entry = rows.get(call.id);
        if (!entry) return;
        entry.block.setLabel(call.summary);
        entry.block.setStatus(
          call.status === "ok" ? "done" : call.status === "declined" ? "skipped" : call.status,
          call.status === "error"
            ? "disclosure__status--error"
            : call.status === "declined"
              ? "disclosure__status--declined"
              : ""
        );
        entry.block.setBody([
          el("div", { class: "tiny", text: "Arguments" }),
          pre(JSON.stringify(call.input, null, 2)),
          call.result ? el("div", { class: "tiny", text: "Result" }) : null,
          call.result ? el("span", { text: call.result }) : null,
        ]);

        // UI-4: a preview card for anything that wrote.
        if (call.snapshotId && call.status === "ok" && !entry.card) {
          entry.card = previewCard({
            label: call.summary,
            thumbnail: call.thumbnailAfter ?? call.thumbnailBefore ?? null,
            snapshotId: call.snapshotId,
          });
          appendBelow(entry.card);
        }
      },

      requestConfirm: (request) =>
        new Promise<boolean>((resolve) => {
          const card = el("div", { class: `confirm${request.destructive ? " confirm--destructive" : ""}` });
          const heading = request.destructive
            ? `${request.summary}. This cannot be undone through PowerPoint's undo.`
            : request.summary;

          const thumb = request.thumbnail
            ? el("img", {
                class: "preview__img",
                src: `data:image/png;base64,${request.thumbnail}`,
                alt: "The slide before this change",
              })
            : null;

          const answer = (ok: boolean) => {
            card.replaceChildren(
              el("div", {
                class: "confirm__text muted",
                text: ok ? "Applied." : "Skipped.",
              })
            );
            resolve(ok);
          };

          append(card, [
            thumb,
            el("div", { class: "confirm__text", text: heading }),
            request.connector
              ? el("div", {
                  class: "tiny",
                  text: `This runs against the "${request.connector}" connector, outside PowerPoint.`,
                })
              : null,
            el(
              "div",
              { class: "confirm__actions" },
              button({ label: request.destructive ? "Delete" : "Apply", variant: request.destructive ? "danger" : "primary", onClick: () => answer(true) }),
              button({ label: "Skip", onClick: () => answer(false) })
            ),
          ]);
          appendBelow(card);
          this.scrollToBottom(true);
        }),

      notice: (text) => appendBelow(el("div", { class: "notice", text })),

      error: (text) => appendBelow(el("div", { class: "notice notice--error", text })),

      finish: (meta) => {
        caret.remove();
        setMarkdown(textBody, markdownSource);
        const parts = [meta.model, meta.usage, meta.cost].filter(Boolean) as string[];
        if (parts.length) {
          clear(metaRow);
          for (const part of parts) metaRow.appendChild(el("span", { text: part }));
          metaRow.classList.remove("hidden");
          container.appendChild(metaRow);
        }
        this.scrollToBottom();
      },

      thinkingText: () => thinkingSource,
    };

    return view;
  }
}

/**
 * UI-4. The thumbnail comes from getImageAsBase64, which renders differently
 * on Windows and Mac — it is an aid, and the snapshot behind Revert is the
 * actual record of what changed.
 */
function previewCard(opts: { label: string; thumbnail: string | null; snapshotId: string }): HTMLElement {
  const status = el("span", { class: "preview__label", text: opts.label });
  const card = el("div", { class: "preview" });

  const revertButton = button({
    label: "Revert",
    onClick: async () => {
      revertButton.disabled = true;
      status.textContent = "Reverting…";
      try {
        await revert(opts.snapshotId);
        status.textContent = "Reverted";
        revertButton.remove();
      } catch (err) {
        status.textContent = errorMessage(err);
        revertButton.disabled = false;
      }
    },
  });

  append(card, [
    opts.thumbnail
      ? el("img", { class: "preview__img", src: `data:image/png;base64,${opts.thumbnail}`, alt: "" })
      : null,
    el("div", { class: "preview__row" }, status, revertButton),
  ]);

  // The button is only meaningful while the snapshot can still restore.
  void getSnapshot(opts.snapshotId).then((snapshot) => {
    if (!snapshot) return;
    if (snapshot.status === "unavailable") {
      revertButton.remove();
      card.appendChild(
        el("div", { class: "preview__row tiny", text: snapshot.reason ?? "Revert is unavailable on this build." })
      );
    } else if (!canRevert(snapshot)) {
      revertButton.disabled = true;
    }
  });

  return card;
}

export function summariseUsage(input: number, output: number, cacheRead: number): string {
  const cached = cacheRead > 0 ? `, ${formatCount(cacheRead)} cached` : "";
  return `${formatCount(input)} in${cached} · ${formatCount(output)} out`;
}
