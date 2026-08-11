/**
 * Model discovery and budgeting (MODEL-1 … MODEL-5, KEY-6).
 *
 * There is no built-in model list anywhere in this codebase, by design. The
 * settings UI is driven entirely by what the endpoint reports; when it reports
 * nothing — Bedrock, Vertex, most gateways — the user types an id and gets a
 * synthetic record with unknown capabilities rather than invented ones.
 */
import { idb } from "../lib/idb.ts";
import type { Effort } from "../lib/store.ts";
import { store } from "../lib/store.ts";
import { createProvider } from "./index.ts";
import type { ModelRecord, Usage } from "./types.ts";

interface CachedCatalog {
  key: string;
  models: ModelRecord[];
  fetchedAt: number;
}

const CACHE_TTL_MS = 12 * 60 * 60 * 1000;

function catalogKey(): string {
  const s = store.settings;
  return `models:${s.provider}:${s.baseUrl}:${s.gcpProject}:${s.awsRegion}`;
}

let memo: CachedCatalog | null = null;

/**
 * MODEL-2: a model id the user typed, with everything unknown left unknown.
 * The thinking controls collapse to "off" plus a manual budget, which is the
 * only safe assumption for an endpoint that will not describe itself.
 */
export function syntheticRecord(id: string): ModelRecord {
  return {
    id,
    displayName: id,
    maxInputTokens: null,
    maxOutputTokens: null,
    supportsImages: false,
    supportsTools: true,
    thinkingTypes: [],
    efforts: [],
    capabilitiesKnown: false,
    inputPricePerMTok: null,
    outputPricePerMTok: null,
    synthetic: true,
  };
}

export async function loadModels(opts: { force?: boolean; signal?: AbortSignal } = {}): Promise<ModelRecord[]> {
  const key = catalogKey();

  if (!opts.force) {
    if (memo?.key === key && Date.now() - memo.fetchedAt < CACHE_TTL_MS) return memo.models;
    const cached = await idb.get<CachedCatalog>("kv", key);
    if (cached && Date.now() - cached.fetchedAt < CACHE_TTL_MS) {
      memo = cached;
      return cached.models;
    }
  }

  const fetched = await createProvider().listModels(opts.signal);
  const models = fetched ?? [];
  memo = { key, models, fetchedAt: Date.now() };
  if (models.length) await idb.put("kv", memo, key).catch(() => undefined);
  return models;
}

/** The record for the active model, synthesising one if it is not in the list. */
export async function activeModelRecord(): Promise<ModelRecord | null> {
  const id = store.activeModel;
  if (!id) return null;
  const models = await loadModels().catch(() => [] as ModelRecord[]);
  return models.find((m) => m.id === id) ?? syntheticRecord(id);
}

/* ------------------------------------------------------------------ effort */

/**
 * THINK-5: deck generation defaults high, single-slide edits medium. Effort
 * governs total spend including how many tool calls the model is willing to
 * make, so low under-explores a deck badly.
 *
 * These are estimates. They are logged on every turn (see agent/loop.ts) so
 * the defaults can be revisited against real transcripts rather than vibes.
 */
export const EFFORT_DEFAULTS = {
  deckGeneration: "high" as Effort,
  slideEdit: "medium" as Effort,
  question: "low" as Effort,
} as const;

export interface ThinkingControls {
  /** THINK-1: only render what the model actually supports. */
  showAdaptive: boolean;
  showBudget: boolean;
  efforts: Effort[];
}

export function thinkingControlsFor(model: ModelRecord | null): ThinkingControls {
  if (!model) return { showAdaptive: false, showBudget: false, efforts: [] };
  if (model.synthetic || !model.capabilitiesKnown) {
    // Nothing was reported about this model. Offer the legacy budget path,
    // which every Messages-API model has accepted, and no effort selector we
    // cannot validate — but never conclude that thinking is unsupported.
    return { showAdaptive: false, showBudget: true, efforts: [] };
  }
  return {
    showAdaptive: model.thinkingTypes.includes("adaptive"),
    showBudget: model.thinkingTypes.includes("enabled"),
    efforts: model.efforts.length ? model.efforts : (["low", "medium", "high"] as Effort[]),
  };
}

/* -------------------------------------------------------------------- cost */

export interface TurnCost {
  usd: number | null;
  /** Set when no price is known, so the UI can offer to capture one. */
  unpriced: boolean;
}

export function costOf(usage: Usage, modelId: string, model?: ModelRecord | null): TurnCost {
  const manual = store.settings.pricing[modelId];
  const inputPrice = manual?.input ?? model?.inputPricePerMTok ?? null;
  const outputPrice = manual?.output ?? model?.outputPricePerMTok ?? null;
  if (inputPrice === null || outputPrice === null) return { usd: null, unpriced: true };

  const cacheRead = manual?.cacheRead ?? inputPrice * 0.1;
  const cacheWrite = manual?.cacheWrite ?? inputPrice * 1.25;

  const usd =
    (usage.input * inputPrice +
      usage.output * outputPrice +
      usage.cacheRead * cacheRead +
      usage.cacheWrite * cacheWrite) /
    1_000_000;
  return { usd, unpriced: false };
}

/* ------------------------------------------------------------------ budget */

export interface ContextCheck {
  ok: boolean;
  estimatedTokens: number;
  limit: number | null;
  message?: string;
}

/**
 * MODEL-5: refuse before the request rather than surfacing a provider error.
 * The estimate is deliberately conservative — being wrong in the safe
 * direction costs a nudge to compact, being wrong the other way costs a
 * failed turn mid-generation.
 */
export function checkContext(estimatedTokens: number, model: ModelRecord | null): ContextCheck {
  const limit = model?.maxInputTokens ?? null;
  if (limit === null) return { ok: true, estimatedTokens, limit };

  const headroom = Math.floor(limit * 0.9);
  if (estimatedTokens <= headroom) return { ok: true, estimatedTokens, limit };

  return {
    ok: false,
    estimatedTokens,
    limit,
    message:
      `This turn would send roughly ${estimatedTokens.toLocaleString()} tokens, and ${model?.displayName ?? "this model"} ` +
      `accepts ${limit.toLocaleString()}. Start a new chat, or remove an attachment — the template catalog and deck ` +
      `context alone are large on a deck this size.`,
  };
}
