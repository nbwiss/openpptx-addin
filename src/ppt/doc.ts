/**
 * Document identity and geometry.
 *
 * The document key scopes per-deck settings, chat history, and the cached
 * layout catalog. It is derived from the presentation id where available; the
 * fallback stores an opaque random id in Office document settings. That id is
 * the only thing this add-in ever writes into the .pptx — no content, no keys,
 * no instructions — so a deck can be shared without leaking configuration.
 */
import { capabilities } from "./caps.ts";

const SETTING_KEY = "openpptx.docId";

let docKeyPromise: Promise<string> | null = null;

export function documentKey(): Promise<string> {
  if (docKeyPromise) return docKeyPromise;
  docKeyPromise = resolveDocumentKey();
  return docKeyPromise;
}

async function resolveDocumentKey(): Promise<string> {
  try {
    const id = await PowerPoint.run(async (context) => {
      const pres = context.presentation;
      pres.load("id");
      await context.sync();
      return pres.id as string | undefined;
    });
    if (id) return `pid:${id}`;
  } catch {
    /* PowerPointApi < 1.5, or the host refused. Fall through. */
  }

  try {
    const settings = Office.context.document.settings;
    let stored = settings.get(SETTING_KEY) as string | null;
    if (!stored) {
      stored = crypto.randomUUID();
      settings.set(SETTING_KEY, stored);
      await new Promise<void>((resolve, reject) =>
        settings.saveAsync((r) =>
          r.status === Office.AsyncResultStatus.Succeeded ? resolve() : reject(r.error)
        )
      );
    }
    return `doc:${stored}`;
  } catch {
    // Read-only document or a host that refuses settings. Per-session only.
    return "session";
  }
}

/** Invalidate on document change so caches do not leak across decks (CTX-2). */
export function resetDocumentKey(): void {
  docKeyPromise = null;
}

export interface SlideSize {
  widthPt: number;
  heightPt: number;
}

const DEFAULT_SIZE: SlideSize = { widthPt: 960, heightPt: 540 }; // 13.333in x 7.5in

let sizeCache: SlideSize | null = null;

/**
 * Slide dimensions in points. PageSetup is PowerPointApi 1.10, so most builds
 * fall back to the value parsed out of presentation.xml by the catalog, and
 * finally to widescreen defaults.
 */
export async function slideSize(fromCatalog?: SlideSize | null): Promise<SlideSize> {
  if (fromCatalog) {
    sizeCache = fromCatalog;
    return sizeCache;
  }
  if (sizeCache) return sizeCache;
  if (capabilities().pageSetup) {
    try {
      sizeCache = await PowerPoint.run(async (context) => {
        const setup = (context.presentation as unknown as { pageSetup: { load(p: string): void; slideWidth: number; slideHeight: number } }).pageSetup;
        setup.load("slideWidth,slideHeight");
        await context.sync();
        return { widthPt: setup.slideWidth, heightPt: setup.slideHeight };
      });
      if (sizeCache && sizeCache.widthPt > 0) return sizeCache;
    } catch {
      /* fall through */
    }
  }
  sizeCache = DEFAULT_SIZE;
  return sizeCache;
}

export function resetSlideSize(): void {
  sizeCache = null;
}
