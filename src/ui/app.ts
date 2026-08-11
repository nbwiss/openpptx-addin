/**
 * The application shell.
 *
 * UI-1: one column. The thread and composer are always the base layer;
 * settings, history, skills and connectors are panels pushed over it inside
 * the same pane. Nothing here opens a modal or a window.
 */
import { ICONS, clear, el } from "../lib/dom.ts";
import { store } from "../lib/store.ts";
import type { Effort } from "../lib/store.ts";
import { errorMessage, formatCost, uid } from "../lib/util.ts";
import { runTurn } from "../agent/loop.ts";
import type { AgentHost, ConfirmRequest, ToolCallView } from "../agent/loop.ts";
import type { Chat, StoredMessage } from "../history/store.ts";
import { newChat, saveChat, titleFrom, toModelMessages } from "../history/store.ts";
import { ingestFile, ingestPastedText, attachmentPrompt } from "../ingest/index.ts";
import type { Attachment } from "../ingest/index.ts";
import { getCatalog, invalidateCatalog } from "../ppt/catalog.ts";
import type { TemplateCatalog } from "../ppt/catalog.ts";
import { documentKey } from "../ppt/doc.ts";
import { readSelection, watchSelection } from "../ppt/selection.ts";
import type { SelectionSnapshot } from "../ppt/selection.ts";
import { selectionForModel } from "../ppt/selection.ts";
import { activeModelRecord, loadModels, thinkingControlsFor } from "../providers/models.ts";
import type { ContentBlock, ModelRecord, Usage } from "../providers/types.ts";
import { Dictation } from "../speech/recorder.ts";
import type { Skill } from "../skills/store.ts";
import { listSkills, parseInvocation, renderInvocation } from "../skills/store.ts";
import { Composer } from "./composer.ts";
import { renderConnectors } from "./connectors.ts";
import { renderHistory } from "./history.ts";
import { iconButton } from "./primitives.ts";
import { applyScale, installScaleShortcuts } from "./scale.ts";
import { renderSettings } from "./settings.ts";
import { renderSkills } from "./skills.ts";
import { Thread, summariseUsage } from "./thread.ts";

export class App {
  readonly root = el("div", { class: "app" });

  #thread = new Thread();
  #composer: Composer;
  #panelHost = el("div", {});
  #title = el("h1", { class: "topbar__title", text: "OpenPPTX AI" });

  #chat: Chat;
  #catalog: TemplateCatalog | null = null;
  #skills: Skill[] = [];
  #models: ModelRecord[] = [];
  #selection: SelectionSnapshot | null = null;
  #docKey = "session";
  #presentationTitle = "";
  #busy = false;
  #abort: AbortController | null = null;
  /** The selection this turn is scoped to, after any chip dismissal (SEL-4). */
  #turnSelection: SelectionSnapshot | null = null;
  /** What the user typed, used for the effort heuristic (THINK-5). */
  #turnText = "";
  #dictation: Dictation;
  #autoAccept = false;

  constructor() {
    this.#chat = newChat("session", "", store.activeModel, store.activeEffort);

    this.#composer = new Composer({
      onSend: (payload) => void this.#send(payload),
      onStop: () => this.#abort?.abort(),
      onAttach: () => this.#pickFiles(),
      onMicStart: () => void this.#dictation.start(),
      onMicStop: () => void this.#dictation.stop(),
      onModelChange: (modelId) => {
        // MODEL-4: the model is remembered per deck.
        store.updateDocPrefs({ model: modelId });
        this.#chat.model = modelId;
        void this.#refreshModelControls();
      },
      onEffortChange: (effort) => {
        store.updateDocPrefs({ effort });
        this.#chat.effort = effort;
      },
    });

    this.#dictation = new Dictation({
      // DICT-6: interim text goes into the field as editable text.
      onInterim: (text) => this.#composer.insertInterim(text),
      onFinal: (text) => {
        this.#composer.commitInterim(text);
        // Never auto-send unless the user chose tap-to-send.
        if (store.settings.sttAutoSend && !this.#dictation.recording) this.#composer.submit();
      },
      onState: (state) => this.#composer.setRecording(state),
      onError: (message) => this.#toast(message),
      onLevel: (level) => this.#composer.setLevel(level),
    });

    this.root.append(this.#topbar(), this.#thread.root, this.#composer.root, this.#panelHost);
    this.#wireGlobal();
  }

  /* --------------------------------------------------------------- startup */

  async start(): Promise<void> {
    applyScale(store.settings.textScale);
    installScaleShortcuts(() => undefined);

    this.#docKey = await documentKey();
    store.setDocKey(this.#docKey);
    this.#presentationTitle = await readPresentationTitle();
    this.#title.textContent = this.#presentationTitle || "OpenPPTX AI";

    this.#chat = newChat(this.#docKey, this.#presentationTitle, store.activeModel, store.activeEffort);

    await this.#refreshSkills();
    this.#renderEmpty();
    await this.#refreshModelControls();

    // CTX-2: built once per document, in the background, never per turn.
    void this.#loadCatalog();

    // SEL-5: event where available, polling always.
    watchSelection((selection) => {
      this.#selection = selection;
      this.#composer.setSelection(selection);
    });

    this.#composer.focus();
  }

  async #loadCatalog(): Promise<void> {
    try {
      this.#catalog = await getCatalog();
      if (this.#catalog.ooxmlError) {
        console.warn("[openpptx] template scan degraded:", this.#catalog.ooxmlError);
      }
    } catch (err) {
      console.warn("[openpptx] template catalog unavailable", err);
      this.#catalog = null;
    }
  }

  async #refreshSkills(): Promise<void> {
    this.#skills = await listSkills(this.#docKey).catch(() => []);
    this.#composer.setSkills(this.#skills);
  }

  async #refreshModelControls(): Promise<void> {
    this.#models = await loadModels().catch(() => []);
    this.#composer.setModels(this.#models, store.activeModel);
    const record = await activeModelRecord();
    const controls = thinkingControlsFor(record);
    // THINK-1: render only the controls this model actually supports.
    this.#composer.setEffortOptions(controls.showAdaptive ? controls.efforts : [], store.activeEffort);
  }

  /* ----------------------------------------------------------------- shell */

  #topbar(): HTMLElement {
    return el(
      "header",
      { class: "topbar" },
      this.#title,
      iconButton({ path: ICONS.plus, label: "New chat", onClick: () => this.#newChat() }),
      iconButton({ path: ICONS.history, label: "Chats", onClick: () => this.#openHistory() }),
      iconButton({ path: ICONS.settings, label: "Settings", onClick: () => this.#openSettings() })
    );
  }

  #renderEmpty(): void {
    this.#thread.renderEmpty(
      this.#skills,
      (skill) => {
        this.#composer.focus();
        void this.#send({ text: `/${skill.slug}`, attachments: [] });
      },
      () => this.#openSkills()
    );
  }

  #wireGlobal(): void {
    this.#composer.root.addEventListener("composer:files", (event) => {
      void this.#ingest(Array.from((event as CustomEvent<File[]>).detail));
    });
    this.#composer.root.addEventListener("composer:auto-accept", (event) => {
      this.#autoAccept = (event as CustomEvent<boolean>).detail;
    });

    // DICT-6: Escape cancels and discards a recording, and never sends.
    window.addEventListener("keydown", (event) => {
      if (event.key === "Escape" && this.#dictation.recording) {
        event.preventDefault();
        this.#composer.clearInterim();
        void this.#dictation.stop({ cancel: true });
      }
    });
  }

  #showPanel(node: HTMLElement): void {
    clear(this.#panelHost);
    this.#panelHost.appendChild(node);
  }

  #closePanel(): void {
    clear(this.#panelHost);
    this.#composer.focus();
  }

  #openSettings(): void {
    this.#showPanel(
      renderSettings({
        onBack: () => this.#closePanel(),
        onOpenSkills: () => this.#openSkills(),
        onOpenConnectors: () => this.#showPanel(renderConnectors({ onBack: () => this.#openSettings() })),
        onProviderChanged: () => void this.#refreshModelControls(),
      })
    );
  }

  #openSkills(): void {
    this.#showPanel(
      renderSkills({
        onBack: () => this.#closePanel(),
        docKey: this.#docKey,
        presentationTitle: this.#presentationTitle,
        onChanged: () => {
          void this.#refreshSkills().then(() => {
            if (this.#chat.messages.length === 0) this.#renderEmpty();
          });
        },
      })
    );
  }

  #openHistory(): void {
    this.#showPanel(
      renderHistory({
        onBack: () => this.#closePanel(),
        currentChatId: this.#chat.messages.length ? this.#chat.id : null,
        onNewChat: () => {
          this.#newChat();
          this.#closePanel();
        },
        onResume: (chat) => {
          this.#resume(chat);
          this.#closePanel();
        },
      })
    );
  }

  /* -------------------------------------------------------------- chatting */

  /** HIST-4: a clean thread; the previous one is already saved. */
  #newChat(): void {
    if (this.#busy) this.#abort?.abort();
    this.#chat = newChat(this.#docKey, this.#presentationTitle, store.activeModel, store.activeEffort);
    this.#renderEmpty();
    this.#composer.focus();
  }

  /** HIST-3: restores the thread, the model and the effort it was using. */
  #resume(chat: Chat): void {
    if (this.#busy) this.#abort?.abort();
    this.#chat = chat;
    if (chat.model) store.updateDocPrefs({ model: chat.model });
    if (chat.effort) store.updateDocPrefs({ effort: chat.effort });
    void this.#refreshModelControls();

    this.#thread.clear();
    for (const message of chat.messages) {
      if (message.role === "user") this.#thread.addUserMessage(message);
      else this.#thread.addStoredAssistantMessage(message);
    }
    this.#thread.scrollToBottom(true);
  }

  async #ingest(files: File[]): Promise<void> {
    for (const file of files) {
      try {
        this.#composer.addAttachment(await ingestFile(file));
      } catch (err) {
        this.#toast(errorMessage(err));
      }
    }
  }

  #pickFiles(): void {
    const picker = el("input", {
      type: "file",
      multiple: true,
      accept: ".pdf,.xlsx,.xlsm,.csv,.tsv,.txt,.md,.json,image/*",
    });
    picker.addEventListener("change", () => void this.#ingest(Array.from(picker.files ?? [])));
    picker.click();
  }

  #toast(message: string): void {
    const view = this.#thread.beginAssistant();
    view.error(message);
    view.finish({});
  }

  /* ------------------------------------------------------------------ turn */

  async #send(payload: { text: string; attachments: Attachment[] }): Promise<void> {
    if (this.#busy) return;
    if (!store.activeModel) {
      this.#toast("Pick a model first — Settings → Provider.");
      this.#openSettings();
      return;
    }

    // SEL-6: read the live selection now, not the value the chip rendered with.
    const liveSelection = await readSelection();
    const selection = this.#composer.isDismissed(liveSelection) ? null : liveSelection;

    const invocation = parseInvocation(payload.text, this.#skills);
    const blocks: ContentBlock[] = [];

    for (const attachment of payload.attachments) {
      if (attachment.image) {
        const record = await activeModelRecord();
        if (record && !record.supportsImages && !record.synthetic) {
          this.#toast(`${record.displayName} does not accept images, so ${attachment.name} was left out.`);
          continue;
        }
        blocks.push({
          type: "image",
          source: { type: "base64", media_type: attachment.image.mediaType, data: attachment.image.data },
        });
      } else {
        blocks.push({ type: "text", text: attachmentPrompt(attachment) });
      }
    }

    // SEL-7: ids, ordinals, shapes and any selected text, plus the scope rule.
    if (selection) {
      blocks.push({
        type: "text",
        text:
          `<selection>\n${JSON.stringify(selectionForModel(selection), null, 2)}\n</selection>\n` +
          `Confine your edits to this selection unless the user asks for something wider.`,
      });
    }

    // SKILL-4: the skill body and the arguments both go to the model.
    blocks.push({ type: "text", text: invocation ? renderInvocation(invocation) : payload.text });

    const userMessage: StoredMessage = {
      id: uid("m_"),
      role: "user",
      content: blocks,
      displayText: payload.text,
      selection,
      attachments: payload.attachments.map((a) => ({ name: a.name, kind: a.kind, bytes: a.bytes })),
      createdAt: Date.now(),
    };

    if (this.#chat.messages.length === 0) {
      this.#thread.clear();
      this.#chat.title = titleFrom(invocation ? `${invocation.skill.name} ${invocation.args}` : payload.text);
    }
    this.#chat.messages.push(userMessage);
    this.#thread.addUserMessage(userMessage);

    this.#turnSelection = selection;
    this.#turnText = payload.text;
    await this.#runTurn();
  }

  async #runTurn(): Promise<void> {
    this.#busy = true;
    this.#composer.setBusy(true);
    this.#abort = new AbortController();

    const view = this.#thread.beginAssistant();
    const toolCalls: ToolCallView[] = [];
    const notices: string[] = [];
    let usage: Usage | undefined;
    let cost: number | null = null;
    let thinkingMs = 0;

    const host: AgentHost = {
      onText: (delta) => view.appendText(delta),
      onThinkingDelta: (delta) => view.thinkingDelta(delta),
      onThinkingEnd: (info) => {
        thinkingMs += info.durationMs;
        view.thinkingEnd(info);
      },
      onToolStart: (call) => view.toolStart(call),
      onToolUpdate: (call) => {
        const index = toolCalls.findIndex((c) => c.id === call.id);
        if (index === -1) toolCalls.push({ ...call });
        else toolCalls[index] = { ...call };
        view.toolUpdate(call);
      },
      onUsage: (next, turnCost) => {
        usage = next;
        cost = turnCost.usd;
      },
      onNotice: (text) => {
        notices.push(text);
        view.notice(text);
      },
      confirm: (request: ConfirmRequest) => view.requestConfirm(request),
    };

    try {
      const result = await runTurn({
        messages: toModelMessages(this.#chat),
        catalog: this.#catalog,
        skills: this.#skills,
        selection: this.#turnSelection,
        userText: this.#turnText,
        autoAccept: this.#autoAccept,
        effort: store.docPrefs.effort,
        host,
        signal: this.#abort.signal,
      });

      // Everything the model produced after the user message we already stored.
      const produced = result.messages.slice(this.#chat.messages.length);
      const assistantBlocks = produced
        .filter((m) => m.role === "assistant")
        .flatMap((m) => m.content);
      const toolResultBlocks = produced.filter((m) => m.role === "user").flatMap((m) => m.content);

      const assistantMessage: StoredMessage = {
        id: uid("m_"),
        role: "assistant",
        content: assistantBlocks,
        toolCalls,
        notices,
        usage,
        costUsd: cost,
        thinking: view.thinkingText() ? { text: view.thinkingText(), durationMs: thinkingMs } : undefined,
        createdAt: Date.now(),
      };
      this.#chat.messages.push(assistantMessage);
      // Tool results are part of the replayable transcript, not of the display.
      if (toolResultBlocks.length) {
        this.#chat.messages.push({
          id: uid("m_"),
          role: "user",
          content: toolResultBlocks,
          createdAt: Date.now(),
        });
      }

      this.#chat.model = result.modelId;
      view.finish({
        model: result.modelId !== store.activeModel ? `via ${result.modelId}` : undefined,
        usage: usage ? summariseUsage(usage.input, usage.output, usage.cacheRead) : undefined,
        cost: cost === null ? undefined : formatCost(cost),
      });

      if (result.stopReason === "cancelled") view.notice("Stopped.");
    } catch (err) {
      view.error(errorMessage(err));
      view.finish({});
    } finally {
      this.#busy = false;
      this.#composer.setBusy(false);
      this.#abort = null;
      await saveChat(this.#chat).catch((err) => console.warn("could not save chat", err));
      // A turn can add or remove slides; the next selection read must not use
      // a stale ordering, and a template change must not persist in cache.
      if (toolCalls.some((c) => c.snapshotId)) invalidateCatalogIfLayoutsChanged();
    }
  }
}

/** Layout sets rarely change mid-session, but adding a master would change one. */
function invalidateCatalogIfLayoutsChanged(): void {
  // Cheap and safe: the next getCatalog() call re-reads layout ids from the
  // host and only re-scans the file if the fingerprint moved (CTX-2).
  invalidateCatalog();
}

async function readPresentationTitle(): Promise<string> {
  try {
    return await PowerPoint.run(async (context) => {
      context.presentation.load("title");
      await context.sync();
      return context.presentation.title ?? "";
    });
  } catch {
    return "";
  }
}
