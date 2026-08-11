/**
 * Settings (SET-1 … SET-8).
 *
 * A panel pushed inside the pane, one column, back arrow and title. There is
 * no account section, because there is no account: the provider section is
 * where a key lives, and the key never leaves this device except to reach the
 * endpoint configured here.
 */
import { ICONS, clear, el } from "../lib/dom.ts";
import type { Child } from "../lib/dom.ts";
import { DEFAULT_SETTINGS, maskKey, store } from "../lib/store.ts";
import type { Effort, ProviderId, SttProviderId } from "../lib/store.ts";
import { errorMessage, formatCount, plural } from "../lib/util.ts";
import { countChats, deleteAllChats } from "../history/store.ts";
import { PROVIDERS, providerLabel } from "../providers/index.ts";
import { loadModels } from "../providers/models.ts";
import { STT_PROVIDERS, sttAdapter } from "../speech/providers.ts";
import { isWebPlatform, requestOfficeMicrophonePermission } from "../speech/permission.ts";
import {
  button,
  field,
  help,
  iconButton,
  input,
  listItem,
  panel,
  row,
  rowBetween,
  section,
  select,
  textarea,
  toggle,
  warnBox,
} from "./primitives.ts";
import { applyScale, nudgeScale } from "./scale.ts";

export interface SettingsHandlers {
  onBack(): void;
  onOpenSkills(): void;
  onOpenConnectors(): void;
  /** Model list or provider changed — the composer needs to re-read. */
  onProviderChanged(): void;
}

export function renderSettings(handlers: SettingsHandlers): HTMLElement {
  const { root, body } = panel({ title: "Settings", onBack: handlers.onBack });

  const rerender = () => {
    clear(body);
    build(body, handlers, rerender);
  };
  rerender();
  return root;
}

function build(body: HTMLElement, handlers: SettingsHandlers, rerender: () => void): void {
  const settings = store.settings;

  /* ---------------------------------------------------------- instructions */

  const globalInstructions = textarea({
    value: settings.instructions,
    rows: 6,
    placeholder:
      "Use Arial throughout. Accent colour is #0B5FFF, secondary is #6B7280. " +
      "Bullets are sentence fragments, never full sentences, and never more than five per slide. " +
      "Always write speaker notes.",
    onChange: (value) => store.update({ instructions: value }),
  });

  const docInstructions = textarea({
    value: store.docPrefs.instructions ?? "",
    rows: 4,
    placeholder: "Anything that applies only to this deck.",
    onChange: (value) => store.updateDocPrefs({ instructions: value }),
  });

  body.appendChild(
    section(
      "Instructions",
      help(
        "How this add-in should work in PowerPoint. These instructions are sent with every message, " +
          "and they override the add-in's own defaults."
      ),
      globalInstructions,
      el("div", { class: "field__label", text: "For this presentation only" }),
      docInstructions
    )
  );

  /* --------------------------------------------------------------- behaviour */

  body.appendChild(
    section(
      "Behaviour",
      toggle({
        label: "Suggest improvements I did not ask for",
        checked: settings.volunteerImprovements,
        onChange: (checked) => store.update({ volunteerImprovements: checked }),
      }),
      help(
        settings.volunteerImprovements
          ? "The assistant may point out a problem it notices nearby, in one sentence, after doing what you asked."
          : "The assistant does only what you asked and says nothing else."
      )
    )
  );

  /* -------------------------------------------------------------- text size */

  const scaleValue = el("span", { class: "stepper__value", text: `${settings.textScale}%` });
  const step = (direction: -1 | 0 | 1) => {
    scaleValue.textContent = `${nudgeScale(direction)}%`;
  };

  body.appendChild(
    section(
      "Text size",
      row(
        button({ label: "−", onClick: () => step(-1), title: "Smaller" }),
        scaleValue,
        button({ label: "+", onClick: () => step(1), title: "Larger" }),
        button({ label: "Reset", variant: "quiet", onClick: () => step(0) })
      ),
      help("Ctrl and plus or minus to change, Ctrl and zero to reset. On a Mac, use Command.")
    )
  );

  /* ---------------------------------------------------------------- provider */

  body.appendChild(providerSection(handlers, rerender));

  /* --------------------------------------------------------------- fallback */

  const fallbackInput = input({
    value: settings.fallbackModel,
    placeholder: "Model id to fall back to",
    onChange: (value) => store.update({ fallbackModel: value.trim() }),
  });

  body.appendChild(
    section(
      "Fallback model",
      toggle({
        label: "Retry on a fallback model",
        checked: settings.fallbackEnabled,
        onChange: (checked) => {
          store.update({ fallbackEnabled: checked });
          rerender();
        },
      }),
      help("When a request fails or the model declines it, retry once on this model instead of stalling the thread."),
      settings.fallbackEnabled ? fallbackInput : null
    )
  );

  /* --------------------------------------------------------------- thinking */

  body.appendChild(
    section(
      "Thinking",
      field(
        "Default effort",
        select<Effort>({
          value: settings.defaultEffort,
          options: [
            { value: "low", label: "Low" },
            { value: "medium", label: "Medium" },
            { value: "high", label: "High" },
          ],
          onChange: (value) => store.update({ defaultEffort: value }),
        }),
        "Deck generation raises this to high and single-slide edits use medium, unless you pick one in the composer."
      ),
      field(
        "Thinking budget for models without effort levels",
        input({
          type: "number",
          value: String(settings.thinkingBudget),
          onChange: (value) => store.update({ thinkingBudget: Math.max(1024, Number(value) || 4096) }),
        }),
        "Tokens. The minimum is 1024."
      )
    )
  );

  /* ------------------------------------------------------------ skills, MCP */

  body.appendChild(
    section(
      "Skills and connectors",
      listItem({ title: "Skills", meta: "Reusable instruction sets, invoked with a slash", onClick: handlers.onOpenSkills }),
      listItem({
        title: "Connectors",
        meta: `${plural(settings.mcpServers.length, "MCP server")} configured`,
        onClick: handlers.onOpenConnectors,
      })
    )
  );

  /* ------------------------------------------------------------ chat history */

  const countLabel = el("span", { class: "muted", text: "…" });
  void countChats().then((n) => (countLabel.textContent = plural(n, "saved chat")));

  const deleteAll = button({
    label: "Delete all",
    variant: "danger",
    onClick: async () => {
      // HIST-6: nothing is stored server-side, so this really is unrecoverable.
      const ok = window.confirm(
        "Delete every saved chat on this device? Nothing is stored on a server, so this cannot be undone."
      );
      if (!ok) return;
      await deleteAllChats();
      countLabel.textContent = plural(0, "saved chat");
    },
  });

  body.appendChild(section("Chat history", rowBetween(countLabel, deleteAll)));

  /* ------------------------------------------------------- export and import */

  body.appendChild(
    section(
      "Configuration",
      help("Export instructions, provider settings and connector definitions. Keys are never included."),
      row(
        button({
          label: "Export",
          onClick: () => {
            const blob = new Blob([store.exportConfig()], { type: "application/json" });
            const url = URL.createObjectURL(blob);
            const link = el("a", { href: url, download: "openpptx-config.json" });
            link.click();
            setTimeout(() => URL.revokeObjectURL(url), 1000);
          },
        }),
        button({
          label: "Import",
          onClick: () => {
            const picker = el("input", { type: "file", accept: "application/json,.json" });
            picker.addEventListener("change", async () => {
              const file = picker.files?.[0];
              if (!file) return;
              try {
                store.importConfig(await file.text());
                applyScale(store.settings.textScale);
                rerender();
              } catch (err) {
                window.alert(errorMessage(err));
              }
            });
            picker.click();
          },
        })
      ),
      el("div", { class: "tiny", text: "Version 1.0.0 · no telemetry, no analytics, no outbound traffic beyond your configured endpoints." })
    )
  );
}

/* ------------------------------------------------------------------ provider */

function providerSection(handlers: SettingsHandlers, rerender: () => void): HTMLElement {
  const settings = store.settings;
  const secrets = store.secrets;
  const children: Child[] = [];

  children.push(
    field(
      "Provider",
      select<ProviderId>({
        value: settings.provider,
        options: PROVIDERS.map((p) => ({ value: p.id, label: p.label })),
        onChange: (value) => {
          const defaults: Record<ProviderId, string> = {
            anthropic: "https://api.anthropic.com",
            bedrock: "",
            vertex: "",
            foundry: "",
            openai: "https://api.openai.com/v1",
            gateway: "http://localhost:11434/v1",
          };
          store.update({ provider: value, baseUrl: defaults[value] });
          handlers.onProviderChanged();
          rerender();
        },
      }),
      PROVIDERS.find((p) => p.id === settings.provider)?.hint
    )
  );

  // KEY-1: say plainly what browser storage is, once, until acknowledged.
  if (!settings.keyRiskAcknowledged) {
    children.push(
      warnBox(
        "Your key is stored in this webview's local storage. That is not a secret store: anything with access to " +
          "this profile can read it, and it is not encrypted. Use a key scoped to this purpose, and revoke it if " +
          "the machine is shared.",
        button({
          label: "Understood",
          variant: "quiet",
          onClick: () => {
            store.update({ keyRiskAcknowledged: true });
            rerender();
          },
        })
      )
    );
  }

  const needsBaseUrl = settings.provider !== "anthropic" && settings.provider !== "bedrock";
  if (needsBaseUrl || settings.provider === "anthropic") {
    children.push(
      field(
        settings.provider === "vertex" ? "API host (optional)" : "Base URL",
        input({
          value: settings.baseUrl,
          placeholder: "https://…",
          onChange: (value) => {
            store.update({ baseUrl: value.trim() });
            handlers.onProviderChanged();
          },
        })
      )
    );
  }

  /* SET-7: masked, with clear and replace — never reveal. */
  const keyRow = (label: string, current: string, apply: (value: string) => void): HTMLElement => {
    const container = el("div", { class: "field" });
    const render = () => {
      clear(container);
      container.appendChild(el("span", { class: "field__label", text: label }));
      if (current) {
        container.appendChild(
          rowBetween(
            el("span", { class: "muted", text: maskKey(current) }),
            row(
              button({
                label: "Replace",
                onClick: () => {
                  current = "";
                  apply("");
                  render();
                },
              }),
              button({
                label: "Clear",
                variant: "danger",
                onClick: () => {
                  current = "";
                  apply("");
                  render();
                },
              })
            )
          )
        );
      } else {
        const box = input({
          type: "password",
          placeholder: "Paste and press Enter",
          onChange: (value) => {
            if (!value.trim()) return;
            current = value.trim();
            apply(current);
            handlers.onProviderChanged();
            render();
          },
        });
        container.appendChild(box);
      }
    };
    render();
    return container;
  };

  switch (settings.provider) {
    case "anthropic":
    case "foundry":
      children.push(keyRow("API key", secrets.apiKey, (v) => store.updateSecrets({ apiKey: v })));
      break;
    case "openai":
    case "gateway":
      children.push(
        keyRow("API key (optional for a local gateway)", secrets.apiKey, (v) => store.updateSecrets({ apiKey: v }))
      );
      break;
    case "bedrock":
      children.push(
        field(
          "Region",
          input({ value: settings.awsRegion, onChange: (v) => store.update({ awsRegion: v.trim() }) })
        ),
        keyRow("Access key id", secrets.awsAccessKeyId, (v) => store.updateSecrets({ awsAccessKeyId: v })),
        keyRow("Secret access key", secrets.awsSecretAccessKey, (v) => store.updateSecrets({ awsSecretAccessKey: v })),
        keyRow("Session token (optional)", secrets.awsSessionToken, (v) => store.updateSecrets({ awsSessionToken: v }))
      );
      break;
    case "vertex":
      children.push(
        field("Project id", input({ value: settings.gcpProject, onChange: (v) => store.update({ gcpProject: v.trim() }) })),
        field("Region", input({ value: settings.gcpRegion, onChange: (v) => store.update({ gcpRegion: v.trim() }) })),
        keyRow("Access token", secrets.gcpAccessToken, (v) => store.updateSecrets({ gcpAccessToken: v })),
        help("Vertex access tokens expire after about an hour. Run `gcloud auth print-access-token` again when calls start failing.")
      );
      break;
  }

  /* MODEL-1 / MODEL-2 */
  const modelStatus = el("span", { class: "tiny", text: "" });
  const modelInput = input({
    value: store.settings.model,
    placeholder: "Model id",
    onChange: (value) => {
      store.update({ model: value.trim() });
      handlers.onProviderChanged();
    },
  });

  const refresh = button({
    label: "Refresh model list",
    onClick: async () => {
      modelStatus.textContent = "Loading…";
      try {
        const models = await loadModels({ force: true });
        modelStatus.textContent = models.length
          ? `${plural(models.length, "model")} available. Pick one in the composer.`
          : "This endpoint does not list models. Type the model id above.";
        handlers.onProviderChanged();
      } catch (err) {
        modelStatus.textContent = errorMessage(err);
      }
    },
  });

  children.push(
    field(
      "Default model",
      modelInput,
      "Used when a presentation has no model of its own. The composer's picker sets the per-deck model."
    ),
    row(refresh, modelStatus)
  );

  /* DICT-5 / DICT-7 */
  const adapter = sttAdapter();
  children.push(
    el("div", { class: "field__label strong", text: "Speech to text" }),
    field(
      "Provider",
      select<SttProviderId>({
        value: settings.sttProvider,
        options: STT_PROVIDERS.map((p) => ({ value: p.id, label: p.label })),
        onChange: (value) => {
          store.update({ sttProvider: value });
          rerender();
        },
      }),
      "Configured separately from the model. Anthropic has no public transcription endpoint, so there is no option to route it there."
    )
  );

  if (settings.sttProvider !== "none") {
    children.push(
      keyRow("Speech key", secrets.sttKey, (v) => store.updateSecrets({ sttKey: v })),
      field(
        "Endpoint (optional)",
        input({ value: settings.sttBaseUrl, onChange: (v) => store.update({ sttBaseUrl: v.trim() }) })
      ),
      settings.sttProvider === "azure"
        ? field("Region", input({ value: settings.sttRegion, onChange: (v) => store.update({ sttRegion: v.trim() }) }))
        : null,
      field(
        settings.sttProvider === "azure" ? "Language" : "Model",
        input({ value: settings.sttModel, onChange: (v) => store.update({ sttModel: v.trim() }) })
      ),
      field(
        "Microphone mode",
        select<"push" | "tap">({
          value: settings.sttMode,
          options: [
            { value: "push", label: "Push to talk (hold the button)" },
            { value: "tap", label: "Tap to start, tap to stop" },
          ],
          onChange: (value) => store.update({ sttMode: value }),
        })
      ),
      toggle({
        label: "Send automatically when I stop talking",
        checked: settings.sttAutoSend,
        onChange: (checked) => store.update({ sttAutoSend: checked }),
      }),
      // DICT-7: say where the audio goes, before the first recording.
      adapter ? el("div", { class: "tiny", text: adapter.destination }) : null,
      adapter && !adapter.supportsInterim
        ? el("div", { class: "tiny", text: "This provider transcribes when you stop; there is no live interim text." })
        : null,
      isWebPlatform()
        ? button({
            label: "Grant microphone access",
            onClick: async () => {
              const outcome = await requestOfficeMicrophonePermission();
              window.alert(outcome.state === "granted" ? "Microphone is available." : outcome.reason);
              if (outcome.state === "needs-reload") window.location.reload();
            },
          })
        : el("div", {
            class: "tiny",
            text: "On desktop the WebView asks for the microphone the first time you record.",
          })
    );
  }

  /* AGENT-3 */
  children.push(
    el("div", { class: "field__label strong", text: "Web content" }),
    field(
      "Fetch proxy (optional)",
      input({
        value: settings.urlProxy,
        placeholder: "https://proxy.example.com/?url={url}",
        onChange: (v) => store.update({ urlProxy: v.trim() }),
      }),
      "A task pane can only fetch sites that allow cross-origin requests. Set a proxy with {url} where the target goes to reach the rest."
    )
  );

  children.push(
    button({
      label: "Reset non-secret settings",
      variant: "quiet",
      onClick: () => {
        if (!window.confirm("Reset every setting except your keys?")) return;
        store.update({ ...DEFAULT_SETTINGS, keyRiskAcknowledged: store.settings.keyRiskAcknowledged });
        applyScale(DEFAULT_SETTINGS.textScale);
        rerender();
      },
    })
  );

  return section(`Provider — ${providerLabel(settings.provider)}`, ...children);
}
