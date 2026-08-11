/**
 * The composer (UI-2, SEL-3, SKILL-2, DICT-2, TOOL-7).
 *
 * The input is a real <textarea> whose value is only ever read, never
 * rewritten, while the user is typing or dictating. That is the whole of
 * DICT-2: Windows Voice typing and macOS Dictation inject characters into the
 * focused native input, and any re-render, node swap, or controlled-value
 * echo loses characters. Nothing in this file replaces the node.
 */
import { ICONS, clear, el, icon } from "../lib/dom.ts";
import { store } from "../lib/store.ts";
import type { Effort } from "../lib/store.ts";
import { formatBytes, truncate } from "../lib/util.ts";
import type { Attachment } from "../ingest/index.ts";
import { attachmentLabel } from "../ingest/index.ts";
import type { SelectionSnapshot } from "../ppt/selection.ts";
import { describeSelection, selectionKind, selectionSignature } from "../ppt/selection.ts";
import type { ModelRecord } from "../providers/types.ts";
import type { Skill } from "../skills/store.ts";
import { matchSkills } from "../skills/store.ts";
import { iconButton } from "./primitives.ts";

export interface ComposerHandlers {
  onSend(payload: { text: string; attachments: Attachment[] }): void;
  onStop(): void;
  onAttach(): void;
  /** DICT-3: the composer decides push-to-talk vs tap from the user's setting. */
  onMicStart(): void;
  onMicStop(): void;
  onModelChange(modelId: string): void;
  onEffortChange(effort: Effort): void;
}

export class Composer {
  readonly root: HTMLElement;

  #chipHost = el("div", {});
  #attachRow = el("div", { class: "attachments hidden" });
  #autocomplete = el("div", { class: "autocomplete hidden", role: "listbox" });
  #recordingBar = el("div", { class: "recording hidden", role: "status" });
  #recordingLevel = el("span", {});
  #input: HTMLTextAreaElement;
  #modelSelect = el("select", { class: "selectbtn", "aria-label": "Model" });
  #effortSelect = el("select", { class: "selectbtn", "aria-label": "Thinking effort" });
  #micButton: HTMLButtonElement;
  #attachButton: HTMLButtonElement;
  #autoAcceptButton: HTMLButtonElement;
  #sendButton: HTMLButtonElement;

  #selection: SelectionSnapshot | null = null;
  /** SEL-4: the signature the user dismissed, so the chip can come back. */
  #dismissedSignature = "";
  #attachments: Attachment[] = [];
  #skills: Skill[] = [];
  #autocompleteIndex = -1;
  #busy = false;
  #recordingState: "idle" | "recording" | "transcribing" = "idle";
  /** Start offset of the provisional dictation span, or null when there is none. */
  #interimStart: number | null = null;
  #interimLength = 0;
  /** TOOL-7: session-only, never persisted, resets on reload. */
  #autoAccept = false;

  readonly #handlers: ComposerHandlers;

  constructor(handlers: ComposerHandlers) {
    this.#handlers = handlers;
    this.#input = el("textarea", {
      class: "composer__input",
      rows: "1",
      placeholder: "Describe a deck, or ask for a change to the selected slides",
      "aria-label": "Message",
      // Native spellcheck and autocorrect stay on: this is prose the user is
      // dictating or typing, not a code field.
      spellcheck: "true",
    });

    this.#micButton = iconButton({ path: ICONS.mic, label: "Dictate", onClick: () => this.#tapMic() });
    this.#wireMic();
    this.#attachButton = iconButton({ path: ICONS.attach, label: "Attach a file", onClick: () => this.#handlers.onAttach() });
    this.#autoAcceptButton = iconButton({
      path: ICONS.doubleChevron,
      label: "Auto-accept edits for this session",
      pressed: false,
      onClick: () => this.#toggleAutoAccept(),
    });

    this.#sendButton = el("button", {
      class: "sendbtn",
      type: "button",
      title: "Send",
      "aria-label": "Send",
    }) as HTMLButtonElement;
    this.#sendButton.appendChild(icon(ICONS.send));
    this.#sendButton.addEventListener("click", () => this.#submit());

    this.#modelSelect.addEventListener("change", () =>
      this.#handlers.onModelChange((this.#modelSelect as HTMLSelectElement).value)
    );
    this.#effortSelect.addEventListener("change", () =>
      this.#handlers.onEffortChange((this.#effortSelect as HTMLSelectElement).value as Effort)
    );

    this.#recordingBar.append(
      el("span", { class: "recording__dot", "aria-hidden": "true" }),
      el("span", { text: "Recording — Escape to discard" }),
      el("span", { class: "recording__level" }, this.#recordingLevel)
    );

    this.root = el(
      "div",
      { class: "composer" },
      this.#autocomplete,
      this.#chipHost,
      this.#attachRow,
      el(
        "div",
        { class: "composer__field" },
        this.#input,
        this.#recordingBar,
        el(
          "div",
          { class: "composer__controls" },
          this.#modelSelect,
          this.#effortSelect,
          el("div", { class: "composer__spacer" }),
          this.#autoAcceptButton,
          this.#attachButton,
          this.#micButton,
          this.#sendButton
        )
      )
    );

    this.#wireInput();
  }

  /* ------------------------------------------------------------- input */

  #wireInput(): void {
    const grow = () => {
      this.#input.style.height = "auto";
      this.#input.style.height = `${Math.min(this.#input.scrollHeight, window.innerHeight * 0.4)}px`;
    };

    // `input` covers typing, paste, and OS dictation injection alike.
    this.#input.addEventListener("input", () => {
      grow();
      this.#updateAutocomplete();
    });
    // Composition events fire for IME and some dictation engines; the
    // autocomplete must not steal keystrokes mid-composition.
    this.#input.addEventListener("compositionstart", () => this.#hideAutocomplete());
    this.#input.addEventListener("compositionend", () => this.#updateAutocomplete());

    this.#input.addEventListener("keydown", (event) => {
      if (this.#handleAutocompleteKey(event)) return;
      if (event.key === "Enter" && !event.shiftKey && !event.isComposing) {
        event.preventDefault();
        this.#submit();
      }
    });

    this.#input.addEventListener("paste", (event) => {
      const files = Array.from(event.clipboardData?.files ?? []);
      if (files.length) {
        event.preventDefault();
        this.root.dispatchEvent(new CustomEvent("composer:files", { detail: files, bubbles: true }));
      }
    });

    this.root.addEventListener("dragover", (event) => event.preventDefault());
    this.root.addEventListener("drop", (event) => {
      const files = Array.from(event.dataTransfer?.files ?? []);
      if (!files.length) return;
      event.preventDefault();
      this.root.dispatchEvent(new CustomEvent("composer:files", { detail: files, bubbles: true }));
    });
  }

  #submit(): void {
    if (this.#busy) {
      this.#handlers.onStop();
      return;
    }
    const text = this.#input.value.trim();
    if (!text && this.#attachments.length === 0) return;

    this.#handlers.onSend({ text, attachments: [...this.#attachments] });

    // Clearing after send is the one write to `value` this class performs, and
    // it happens when nothing is being injected.
    this.#input.value = "";
    this.#input.style.height = "auto";
    this.#attachments = [];
    this.#renderAttachments();
    this.#hideAutocomplete();
  }

  focus(): void {
    this.#input.focus();
  }

  /** Lets dictation auto-send when the user chose tap-to-send (DICT-6). */
  submit(): void {
    this.#submit();
  }

  /** Used by dictation to append recognised text without disturbing the caret. */
  insertText(text: string): void {
    const node = this.#input;
    const start = node.selectionStart ?? node.value.length;
    const end = node.selectionEnd ?? start;
    const needsSpace = start > 0 && !/\s$/.test(node.value.slice(0, start));
    const insert = (needsSpace ? " " : "") + text;
    node.setRangeText(insert, start, end, "end");
    node.dispatchEvent(new Event("input", { bubbles: true }));
    node.focus();
  }

  get value(): string {
    return this.#input.value;
  }

  /* ------------------------------------------------------------- state */

  setBusy(busy: boolean): void {
    this.#busy = busy;
    this.#sendButton.classList.toggle("sendbtn--stop", busy);
    this.#sendButton.title = busy ? "Stop" : "Send";
    this.#sendButton.setAttribute("aria-label", busy ? "Stop" : "Send");
    clear(this.#sendButton);
    this.#sendButton.appendChild(icon(busy ? ICONS.stop : ICONS.send));
    this.#attachButton.disabled = busy;
    this.#micButton.disabled = busy;
  }

  get autoAccept(): boolean {
    return this.#autoAccept;
  }

  #toggleAutoAccept(): void {
    this.#autoAccept = !this.#autoAccept;
    this.#autoAcceptButton.setAttribute("aria-pressed", String(this.#autoAccept));
    this.#autoAcceptButton.title = this.#autoAccept
      ? "Auto-accepting edits this session. Deletions still ask."
      : "Auto-accept edits for this session";
    this.root.dispatchEvent(
      new CustomEvent("composer:auto-accept", { detail: this.#autoAccept, bubbles: true })
    );
  }

  /* -------------------------------------------------------- model picker */

  /** MODEL-3: the picker lives here, one tap from the message being sent. */
  setModels(models: ModelRecord[], activeId: string): void {
    const select = this.#modelSelect as HTMLSelectElement;
    clear(select);

    if (models.length === 0) {
      select.appendChild(
        el("option", { value: activeId, text: activeId || "No model set" })
      );
      select.disabled = true;
    } else {
      select.disabled = false;
      for (const model of models) {
        select.appendChild(
          el("option", {
            value: model.id,
            text: truncate(model.displayName, 40),
            selected: model.id === activeId,
          })
        );
      }
      if (activeId && !models.some((m) => m.id === activeId)) {
        select.insertBefore(
          el("option", { value: activeId, text: `${truncate(activeId, 36)} (custom)`, selected: true }),
          select.firstChild
        );
      }
    }
    select.value = activeId;
  }

  /** THINK-1: only the controls the model actually supports are rendered. */
  setEffortOptions(efforts: Effort[], active: Effort): void {
    const select = this.#effortSelect as HTMLSelectElement;
    clear(select);
    if (efforts.length === 0) {
      select.classList.add("hidden");
      return;
    }
    select.classList.remove("hidden");
    for (const effort of efforts) {
      select.appendChild(
        el("option", { value: effort, text: `${effort} effort`, selected: effort === active })
      );
    }
    select.value = active;
  }

  /* ------------------------------------------------------- selection chip */

  /** SEL-3 / SEL-9: rendered only when something is selected. */
  setSelection(selection: SelectionSnapshot | null): void {
    this.#selection = selection;
    clear(this.#chipHost);
    if (!selection) return;

    const signature = selectionSignature(selection);
    if (signature === this.#dismissedSignature) return;

    const kind = selectionKind(selection);
    const chip = el(
      "div",
      { class: `chip${kind === "text" ? " chip--text" : ""}`, role: "status" },
      el("span", { class: "chip__label", text: describeSelection(selection) })
    );

    const close = el("button", {
      class: "chip__close",
      type: "button",
      "aria-label": "Ignore this selection for the next message",
      title: "Ignore this selection for the next message",
    });
    close.appendChild(icon(ICONS.x, 12));
    close.addEventListener("click", () => {
      // SEL-4: only the request context changes; PowerPoint's own selection
      // is left exactly as the user set it.
      this.#dismissedSignature = signature;
      clear(this.#chipHost);
    });
    chip.appendChild(close);
    this.#chipHost.appendChild(chip);
  }

  /** SEL-6: the caller re-reads at send time and asks whether it still counts. */
  isDismissed(selection: SelectionSnapshot | null): boolean {
    return selection !== null && selectionSignature(selection) === this.#dismissedSignature;
  }

  /* --------------------------------------------------------- attachments */

  addAttachment(attachment: Attachment): void {
    this.#attachments.push(attachment);
    this.#renderAttachments();
  }

  #renderAttachments(): void {
    clear(this.#attachRow);
    this.#attachRow.classList.toggle("hidden", this.#attachments.length === 0);
    for (const attachment of this.#attachments) {
      const chip = el(
        "div",
        { class: "chip", title: attachment.warning ?? `${attachment.name} · ${formatBytes(attachment.bytes)}` },
        el("span", { class: "chip__label", text: attachmentLabel(attachment) })
      );
      const remove = el("button", { class: "chip__close", type: "button", "aria-label": `Remove ${attachment.name}` });
      remove.appendChild(icon(ICONS.x, 12));
      remove.addEventListener("click", () => {
        this.#attachments = this.#attachments.filter((a) => a.id !== attachment.id);
        this.#renderAttachments();
      });
      chip.appendChild(remove);
      this.#attachRow.appendChild(chip);
    }
  }

  /* -------------------------------------------------------------- skills */

  setSkills(skills: Skill[]): void {
    this.#skills = skills;
  }

  /** SKILL-2: a slash at the start of the message opens the skill list. */
  #updateAutocomplete(): void {
    const value = this.#input.value;
    const caret = this.#input.selectionStart ?? value.length;
    const isSlashPrefix = value.startsWith("/") && !/\s/.test(value.slice(0, caret));
    if (!isSlashPrefix || this.#skills.length === 0) return this.#hideAutocomplete();

    const matches = matchSkills(value.slice(0, caret), this.#skills).slice(0, 6);
    if (matches.length === 0) return this.#hideAutocomplete();

    clear(this.#autocomplete);
    this.#autocompleteIndex = 0;
    matches.forEach((skill, index) => {
      const item = el(
        "button",
        {
          class: "autocomplete__item",
          type: "button",
          role: "option",
          "aria-selected": String(index === 0),
        },
        el("span", { text: `/${skill.slug}` }),
        el("span", { class: "autocomplete__desc", text: skill.description || skill.name })
      );
      item.addEventListener("click", () => this.#applySkill(skill));
      this.#autocomplete.appendChild(item);
    });
    this.#autocomplete.classList.remove("hidden");
  }

  #hideAutocomplete(): void {
    this.#autocomplete.classList.add("hidden");
    this.#autocompleteIndex = -1;
  }

  #handleAutocompleteKey(event: KeyboardEvent): boolean {
    if (this.#autocomplete.classList.contains("hidden")) return false;
    const items = Array.from(this.#autocomplete.children) as HTMLElement[];
    if (items.length === 0) return false;

    if (event.key === "ArrowDown" || event.key === "ArrowUp") {
      event.preventDefault();
      const delta = event.key === "ArrowDown" ? 1 : -1;
      this.#autocompleteIndex = (this.#autocompleteIndex + delta + items.length) % items.length;
      items.forEach((item, i) => item.setAttribute("aria-selected", String(i === this.#autocompleteIndex)));
      return true;
    }
    if (event.key === "Enter" || event.key === "Tab") {
      event.preventDefault();
      items[Math.max(this.#autocompleteIndex, 0)].click();
      return true;
    }
    if (event.key === "Escape") {
      event.preventDefault();
      this.#hideAutocomplete();
      return true;
    }
    return false;
  }

  #applySkill(skill: Skill): void {
    const value = this.#input.value;
    const rest = value.replace(/^\/\S*/, "").trimStart();
    this.#input.value = `/${skill.slug} ${rest}`;
    this.#hideAutocomplete();
    this.#input.focus();
    this.#input.setSelectionRange(this.#input.value.length, this.#input.value.length);
  }

  /* ------------------------------------------------------------ dictation */

  /*
   * DICT-6: interim results land in the textarea as ordinary editable text,
   * replacing the previous interim span in place. Once a segment is final the
   * range is released and the next interim starts after it, so voice and
   * typing mix in one message.
   *
   * These write to the field, unlike everything else in this class — but only
   * while the in-pane recorder is running. OS dictation never reaches here, so
   * the DICT-2 invariant still holds.
   */
  insertInterim(text: string): void {
    const node = this.#input;
    if (this.#interimStart === null) {
      const caret = node.selectionStart ?? node.value.length;
      const needsSpace = caret > 0 && !/\s$/.test(node.value.slice(0, caret));
      if (needsSpace) node.setRangeText(" ", caret, caret, "end");
      this.#interimStart = caret + (needsSpace ? 1 : 0);
      this.#interimLength = 0;
    }
    node.setRangeText(text, this.#interimStart, this.#interimStart + this.#interimLength, "end");
    this.#interimLength = text.length;
    node.dispatchEvent(new Event("input", { bubbles: true }));
  }

  commitInterim(text: string): void {
    if (this.#interimStart === null) {
      this.insertText(text);
      return;
    }
    const node = this.#input;
    node.setRangeText(text, this.#interimStart, this.#interimStart + this.#interimLength, "end");
    this.#interimStart = null;
    this.#interimLength = 0;
    node.dispatchEvent(new Event("input", { bubbles: true }));
  }

  /** Escape during a recording discards whatever was provisional. */
  clearInterim(): void {
    if (this.#interimStart === null) return;
    const node = this.#input;
    node.setRangeText("", this.#interimStart, this.#interimStart + this.#interimLength, "end");
    this.#interimStart = null;
    this.#interimLength = 0;
    node.dispatchEvent(new Event("input", { bubbles: true }));
  }

  #wireMic(): void {
    // Push-to-talk needs pointer events; tap-to-start is handled by the click
    // listener the button already carries.
    this.#micButton.addEventListener("pointerdown", (event) => {
      if (store.settings.sttMode !== "push") return;
      event.preventDefault();
      this.#micButton.setPointerCapture?.(event.pointerId);
      this.#handlers.onMicStart();
    });
    const release = (event: PointerEvent) => {
      if (store.settings.sttMode !== "push") return;
      if (this.#recordingState !== "recording") return;
      this.#micButton.releasePointerCapture?.(event.pointerId);
      this.#handlers.onMicStop();
    };
    this.#micButton.addEventListener("pointerup", release);
    this.#micButton.addEventListener("pointercancel", release);
  }

  #tapMic(): void {
    // A click also fires after a push-to-talk release; ignore it in that mode.
    if (store.settings.sttMode === "push") return;
    if (this.#recordingState === "recording") this.#handlers.onMicStop();
    else this.#handlers.onMicStart();
  }

  setRecording(state: "idle" | "recording" | "transcribing"): void {
    this.#recordingState = state;
    this.#recordingBar.classList.toggle("hidden", state === "idle");
    this.#micButton.setAttribute("aria-pressed", String(state === "recording"));
    if (state === "transcribing") {
      this.#recordingBar.replaceChildren(el("span", { text: "Transcribing…" }));
    } else if (state === "recording") {
      this.#recordingBar.replaceChildren(
        el("span", { class: "recording__dot", "aria-hidden": "true" }),
        el("span", { text: "Recording — Escape to discard" }),
        el("span", { class: "recording__level" }, this.#recordingLevel)
      );
    }
  }

  setLevel(level: number): void {
    this.#recordingLevel.style.width = `${Math.round(Math.min(1, level) * 100)}%`;
  }
}
