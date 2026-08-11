/**
 * Settings persistence.
 *
 * KEY-1 / SET-8: secrets live in a separate bucket from everything else, so
 * "export configuration" is a whitelist by construction rather than a
 * redaction pass someone will eventually forget to update.
 *
 * Nothing here is written into the .pptx. Per-document preferences are keyed
 * by a document identifier held locally (see ppt/doc.ts), so opening a deck on
 * another machine simply falls back to the global defaults rather than
 * shipping settings around inside the file.
 */
import { Emitter } from "./util.ts";

export type ProviderId = "anthropic" | "bedrock" | "vertex" | "foundry" | "openai" | "gateway";
export type Effort = "low" | "medium" | "high";
export type SttProviderId = "none" | "azure" | "deepgram" | "whisper";

export interface McpServerConfig {
  id: string;
  name: string;
  url: string;
  transport: "http" | "sse";
  enabled: boolean;
  /** Tool names the user has explicitly allowed (CONN-3). Empty means none. */
  enabledTools: string[];
  /** Header name for the credential, e.g. "Authorization". */
  authHeader?: string;
}

export interface Settings {
  provider: ProviderId;
  baseUrl: string;
  model: string;
  awsRegion: string;
  gcpProject: string;
  gcpRegion: string;
  sttProvider: SttProviderId;
  sttBaseUrl: string;
  sttRegion: string;
  sttModel: string;
  sttMode: "push" | "tap";
  sttAutoSend: boolean;
  instructions: string;
  volunteerImprovements: boolean;
  fallbackEnabled: boolean;
  fallbackModel: string;
  textScale: number;
  defaultEffort: Effort;
  thinkingBudget: number;
  urlProxy: string;
  mcpServers: McpServerConfig[];
  /**
   * KEY-6: per-million-token prices keyed by model id, used when the models
   * endpoint does not report pricing. User-editable and never shipped with a
   * default table — a stale hardcoded price list is worse than no number.
   */
  pricing: Record<string, { input: number; output: number; cacheRead?: number; cacheWrite?: number }>;
  /** Set once the user has acknowledged the browser-storage warning (KEY-1). */
  keyRiskAcknowledged: boolean;
}

export interface Secrets {
  apiKey: string;
  awsAccessKeyId: string;
  awsSecretAccessKey: string;
  awsSessionToken: string;
  gcpAccessToken: string;
  sttKey: string;
  /** MCP server id -> credential value (CONN-2). */
  mcp: Record<string, string>;
}

export interface DocPrefs {
  model?: string;
  effort?: Effort;
  instructions?: string;
}

const SETTINGS_KEY = "openpptx.settings.v1";
const SECRETS_KEY = "openpptx.secrets.v1";
const DOCPREFS_KEY = "openpptx.docprefs.v1";

export const DEFAULT_SETTINGS: Settings = {
  provider: "anthropic",
  baseUrl: "https://api.anthropic.com",
  model: "",
  awsRegion: "us-east-1",
  gcpProject: "",
  gcpRegion: "us-east5",
  sttProvider: "none",
  sttBaseUrl: "",
  sttRegion: "",
  sttModel: "",
  sttMode: "push",
  sttAutoSend: false,
  instructions: "",
  volunteerImprovements: true,
  fallbackEnabled: true,
  fallbackModel: "",
  textScale: 100,
  defaultEffort: "medium",
  thinkingBudget: 4096,
  urlProxy: "",
  mcpServers: [],
  pricing: {},
  keyRiskAcknowledged: false,
};

const EMPTY_SECRETS: Secrets = {
  apiKey: "",
  awsAccessKeyId: "",
  awsSecretAccessKey: "",
  awsSessionToken: "",
  gcpAccessToken: "",
  sttKey: "",
  mcp: {},
};

function read<T>(key: string, fallback: T): T {
  try {
    const raw = localStorage.getItem(key);
    if (!raw) return structuredClone(fallback);
    return { ...structuredClone(fallback), ...(JSON.parse(raw) as object) } as T;
  } catch {
    return structuredClone(fallback);
  }
}

function write(key: string, value: unknown): void {
  try {
    localStorage.setItem(key, JSON.stringify(value));
  } catch (err) {
    // Quota or a locked-down webview. Surfacing this matters: the user would
    // otherwise think their key was saved.
    console.error("settings write failed", err);
    throw new Error("Could not save settings — this Office webview is blocking local storage.");
  }
}

class Store {
  #settings: Settings = read(SETTINGS_KEY, DEFAULT_SETTINGS);
  #secrets: Secrets = read(SECRETS_KEY, EMPTY_SECRETS);
  #docPrefs: Record<string, DocPrefs> = read(DOCPREFS_KEY, {} as Record<string, DocPrefs>);
  #docKey = "default";

  readonly events = new Emitter<{ settings: Settings; secrets: Secrets; docPrefs: DocPrefs }>();

  get settings(): Readonly<Settings> {
    return this.#settings;
  }

  get secrets(): Readonly<Secrets> {
    return this.#secrets;
  }

  setDocKey(key: string): void {
    this.#docKey = key;
    this.events.emit("docPrefs", this.docPrefs);
  }

  get docKey(): string {
    return this.#docKey;
  }

  get docPrefs(): Readonly<DocPrefs> {
    return this.#docPrefs[this.#docKey] ?? {};
  }

  update(patch: Partial<Settings>): void {
    this.#settings = { ...this.#settings, ...patch };
    write(SETTINGS_KEY, this.#settings);
    this.events.emit("settings", this.#settings);
  }

  updateSecrets(patch: Partial<Secrets>): void {
    this.#secrets = { ...this.#secrets, ...patch };
    write(SECRETS_KEY, this.#secrets);
    this.events.emit("secrets", this.#secrets);
  }

  updateDocPrefs(patch: Partial<DocPrefs>): void {
    this.#docPrefs[this.#docKey] = { ...this.docPrefs, ...patch };
    write(DOCPREFS_KEY, this.#docPrefs);
    this.events.emit("docPrefs", this.docPrefs);
  }

  /** MODEL-4: the deck's model wins over the global default. */
  get activeModel(): string {
    return this.docPrefs.model || this.#settings.model;
  }

  get activeEffort(): Effort {
    return this.docPrefs.effort || this.#settings.defaultEffort;
  }

  /** AGENT-2: global instructions, then per-deck instructions. */
  get combinedInstructions(): string {
    return [this.#settings.instructions.trim(), (this.docPrefs.instructions ?? "").trim()]
      .filter(Boolean)
      .join("\n\n");
  }

  /** SET-8: full configuration minus every secret. */
  exportConfig(): string {
    return JSON.stringify(
      {
        kind: "openpptx-addin-config",
        version: 1,
        exportedAt: new Date().toISOString(),
        settings: this.#settings,
        docPrefs: this.#docPrefs,
      },
      null,
      2
    );
  }

  importConfig(json: string): void {
    const parsed = JSON.parse(json) as { kind?: string; settings?: Partial<Settings>; docPrefs?: Record<string, DocPrefs> };
    if (parsed.kind !== "openpptx-addin-config") throw new Error("Not an OpenPPTX configuration file.");
    if (parsed.settings) this.update(parsed.settings);
    if (parsed.docPrefs) {
      this.#docPrefs = { ...this.#docPrefs, ...parsed.docPrefs };
      write(DOCPREFS_KEY, this.#docPrefs);
    }
  }

  clearSecrets(): void {
    this.#secrets = structuredClone(EMPTY_SECRETS);
    write(SECRETS_KEY, this.#secrets);
    this.events.emit("secrets", this.#secrets);
  }
}

export const store = new Store();

/** SET-7: never show a stored key back to the user, only prove one is there. */
export function maskKey(key: string): string {
  if (!key) return "Not set";
  return key.length <= 4 ? "••••" : `•••• ${key.slice(-4)}`;
}
