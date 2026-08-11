/**
 * Speaker notes.
 *
 * The PowerPoint JavaScript API has no notes surface at any requirement set —
 * Slide exposes background, shapes, layout, tags and hyperlinks, and nothing
 * for the notes pane. So notes are handled through the package:
 *
 *   read  — unzip the deck (or a single exported slide) and pull the text out
 *           of the notesSlide part. Cheap and lossless.
 *   write — export the slide, graft a notesSlide part onto it, delete the
 *           original and re-insert the rebuilt one in place.
 *
 * The write path is a genuine round-trip and carries a real cost: the slide is
 * recreated, so its slide id and its shapes' ids change. Callers must treat a
 * notes write as invalidating any ids they were holding, and the tool that
 * exposes it says so in its description.
 */
import { base64ToBytes, bytesToBase64 } from "../lib/util.ts";
import {
  REL_TYPE,
  XML_DECL,
  NS,
  parseXml,
  readRels,
  resolvePath,
  tags,
  tag,
  textOf,
  unzip,
  xesc,
  zip,
} from "../lib/ooxml.ts";
import type { Package } from "../lib/ooxml.ts";
import { capabilities, requireCap } from "./caps.ts";
import { CONTENT_TYPES } from "./pptx-shell.ts";
import { invalidateSlideOrder } from "./selection.ts";
import { getPresentationBytes } from "./catalog.ts";

/** Concatenates the <a:t> runs of a notesSlide, skipping the slide-number placeholder. */
function notesTextFrom(pkg: Package, notesPath: string): string {
  const xml = textOf(pkg, notesPath);
  if (!xml) return "";
  const doc = parseXml(xml);
  const out: string[] = [];
  for (const sp of tags(doc.documentElement, "sp")) {
    const ph = tag(sp, "ph");
    if (ph?.getAttribute("type") === "sldNum") continue;
    const txBody = tag(sp, "txBody");
    if (!txBody) continue;
    for (const para of tags(txBody, "p")) {
      out.push(
        tags(para, "t")
          .map((t) => t.textContent ?? "")
          .join("")
      );
    }
  }
  return out.join("\n").trim();
}

function slidePartPath(pkg: Package): string | null {
  const rel = readRels(pkg, "ppt/presentation.xml").find((r) => r.type === REL_TYPE.slide);
  return rel ? resolvePath("ppt/presentation.xml", rel.target) : null;
}

function notesPathFor(pkg: Package, slidePath: string): string | null {
  const rel = readRels(pkg, slidePath).find((r) => r.type === REL_TYPE.notesSlide);
  return rel ? resolvePath(slidePath, rel.target) : null;
}

/** Notes for every slide in the open deck, keyed by one-based slide number. */
export async function readAllNotes(): Promise<Map<number, string>> {
  const pkg = unzip(await getPresentationBytes());
  const presXml = textOf(pkg, "ppt/presentation.xml");
  const out = new Map<number, string>();
  if (!presXml) return out;

  const rels = new Map(readRels(pkg, "ppt/presentation.xml").map((r) => [r.id, r]));
  const sldIds = tags(parseXml(presXml).documentElement, "sldId");

  sldIds.forEach((sldId, i) => {
    const rid = sldId.getAttributeNS(NS.r, "id") ?? sldId.getAttribute("r:id");
    const rel = rid ? rels.get(rid) : undefined;
    if (!rel) return;
    const slidePath = resolvePath("ppt/presentation.xml", rel.target);
    const notesPath = notesPathFor(pkg, slidePath);
    if (!notesPath) return;
    const text = notesTextFrom(pkg, notesPath);
    if (text) out.set(i + 1, text);
  });

  return out;
}

export async function readSpeakerNotes(slideId: string): Promise<string> {
  requireCap(capabilities().exportSlide, "Reading speaker notes");
  const b64 = await PowerPoint.run(async (context) => {
    const slide = context.presentation.slides.getItem(slideId);
    const data = slide.exportAsBase64();
    await context.sync();
    return data.value;
  });
  const pkg = unzip(base64ToBytes(b64));
  const slidePath = slidePartPath(pkg);
  if (!slidePath) return "";
  const notesPath = notesPathFor(pkg, slidePath);
  return notesPath ? notesTextFrom(pkg, notesPath) : "";
}

function buildNotesSlideXml(text: string): string {
  const paras = text
    .split(/\r?\n/)
    .map((line) => `<a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>${xesc(line)}</a:t></a:r></a:p>`)
    .join("");
  return (
    XML_DECL +
    `<p:notes xmlns:a="${NS.a}" xmlns:r="${NS.r}" xmlns:p="${NS.p}"><p:cSld><p:spTree>` +
    `<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
    `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>` +
    `<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>` +
    `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes Placeholder 1"/>` +
    `<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>` +
    `<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>${paras || "<a:p/>"}</p:txBody></p:sp>` +
    `</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>`
  );
}

function serialize(doc: Document): string {
  return XML_DECL + new XMLSerializer().serializeToString(doc.documentElement);
}

/** Adds a relationship to an existing .rels part, returning the new id. */
function addRel(pkg: Package, partPath: string, type: string, target: string): string {
  const segs = partPath.split("/");
  const relsPath = [...segs.slice(0, -1), "_rels", segs[segs.length - 1] + ".rels"].join("/");
  const existing = textOf(pkg, relsPath);
  const doc = existing
    ? parseXml(existing)
    : parseXml(XML_DECL + `<Relationships xmlns="${NS.rel}"/>`);

  const used = new Set(tags(doc.documentElement, "Relationship").map((r) => r.getAttribute("Id")));
  let n = used.size + 1;
  while (used.has(`rId${n}`)) n++;
  const id = `rId${n}`;

  const rel = doc.createElementNS(NS.rel, "Relationship");
  rel.setAttribute("Id", id);
  rel.setAttribute("Type", type);
  rel.setAttribute("Target", target);
  doc.documentElement.appendChild(rel);

  pkg[relsPath] = new TextEncoder().encode(serialize(doc));
  return id;
}

function ensureOverride(pkg: Package, partName: string, contentType: string): void {
  const xml = textOf(pkg, "[Content_Types].xml");
  if (!xml) return;
  const doc = parseXml(xml);
  const already = tags(doc.documentElement, "Override").some((o) => o.getAttribute("PartName") === partName);
  if (already) return;
  const node = doc.createElementNS(NS.ct, "Override");
  node.setAttribute("PartName", partName);
  node.setAttribute("ContentType", contentType);
  doc.documentElement.appendChild(node);
  pkg["[Content_Types].xml"] = new TextEncoder().encode(serialize(doc));
}

/**
 * Guarantees the package has a notes master and that presentation.xml points at
 * it. The element must sit between sldMasterIdLst and sldIdLst; anywhere else
 * and PowerPoint rejects the file.
 */
function ensureNotesMaster(pkg: Package): void {
  const presRels = readRels(pkg, "ppt/presentation.xml");
  if (presRels.some((r) => r.type === REL_TYPE.notesMaster)) return;

  const masterPath = "ppt/notesMasters/notesMaster1.xml";
  pkg[masterPath] = new TextEncoder().encode(
    XML_DECL +
      `<p:notesMaster xmlns:a="${NS.a}" xmlns:r="${NS.r}" xmlns:p="${NS.p}"><p:cSld><p:spTree>` +
      `<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
      `<p:grpSpPr/></p:spTree></p:cSld>` +
      `<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" ` +
      `accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>` +
      `<p:notesStyle/></p:notesMaster>`
  );

  const themeRel = readRels(pkg, "ppt/slideMasters/slideMaster1.xml").find((r) => r.type === REL_TYPE.theme);
  pkg["ppt/notesMasters/_rels/notesMaster1.xml.rels"] = new TextEncoder().encode(
    XML_DECL +
      `<Relationships xmlns="${NS.rel}">` +
      `<Relationship Id="rId1" Type="${REL_TYPE.theme}" Target="${themeRel ? "../" + resolvePath("ppt/slideMasters/x", themeRel.target).replace(/^ppt\//, "") : "../theme/theme1.xml"}"/>` +
      `</Relationships>`
  );

  ensureOverride(pkg, "/" + masterPath, CONTENT_TYPES.notesMaster);
  const relId = addRel(pkg, "ppt/presentation.xml", REL_TYPE.notesMaster, "notesMasters/notesMaster1.xml");

  const presXml = textOf(pkg, "ppt/presentation.xml");
  if (!presXml) return;
  const doc = parseXml(presXml);
  const root = doc.documentElement;
  if (tag(root, "notesMasterIdLst")) return;

  const lst = doc.createElementNS(NS.p, "p:notesMasterIdLst");
  const id = doc.createElementNS(NS.p, "p:notesMasterId");
  id.setAttributeNS(NS.r, "r:id", relId);
  lst.appendChild(id);

  const sldMasterLst = tag(root, "sldMasterIdLst");
  root.insertBefore(lst, sldMasterLst ? sldMasterLst.nextSibling : root.firstChild);
  pkg["ppt/presentation.xml"] = new TextEncoder().encode(serialize(doc));
}

/**
 * Replaces the speaker notes on a slide. Returns the id of the rebuilt slide —
 * the original id is gone.
 */
export async function setSpeakerNotes(slideId: string, notes: string): Promise<string> {
  requireCap(capabilities().exportSlide, "Setting speaker notes");

  const { base64, index, previousId } = await PowerPoint.run(async (context) => {
    const all = context.presentation.slides;
    all.load("items/id");
    await context.sync();
    const order = all.items.map((s) => s.id);
    const at = order.indexOf(slideId);
    if (at < 0) throw new Error(`Slide ${slideId} no longer exists.`);
    const data = context.presentation.slides.getItem(slideId).exportAsBase64();
    await context.sync();
    return { base64: data.value, index: at, previousId: at > 0 ? order[at - 1] : null };
  });

  const pkg = unzip(base64ToBytes(base64));
  const slidePath = slidePartPath(pkg);
  if (!slidePath) throw new Error("Exported slide package had no slide part.");

  const existing = notesPathFor(pkg, slidePath);
  const notesPath = existing ?? "ppt/notesSlides/notesSlide1.xml";

  pkg[notesPath] = new TextEncoder().encode(buildNotesSlideXml(notes));

  if (!existing) {
    ensureNotesMaster(pkg);
    ensureOverride(pkg, "/" + notesPath, CONTENT_TYPES.notesSlide);
    addRel(pkg, slidePath, REL_TYPE.notesSlide, "../notesSlides/notesSlide1.xml");
    pkg["ppt/notesSlides/_rels/notesSlide1.xml.rels"] = new TextEncoder().encode(
      XML_DECL +
        `<Relationships xmlns="${NS.rel}">` +
        `<Relationship Id="rId1" Type="${REL_TYPE.notesMaster}" Target="../notesMasters/notesMaster1.xml"/>` +
        `<Relationship Id="rId2" Type="${REL_TYPE.slide}" Target="../slides/${slidePath.split("/").pop()}"/>` +
        `</Relationships>`
    );
  }

  const rebuilt = bytesToBase64(zip(pkg));

  const newId = await PowerPoint.run(async (context) => {
    context.presentation.slides.getItem(slideId).delete();
    await context.sync();

    context.presentation.insertSlidesFromBase64(rebuilt, {
      formatting: PowerPoint.InsertSlideFormatting.keepSourceFormatting,
      ...(previousId ? { targetSlideId: previousId } : {}),
    });
    await context.sync();

    const all = context.presentation.slides;
    all.load("items/id");
    await context.sync();
    return all.items[index]?.id ?? all.items[0]?.id ?? "";
  });

  invalidateSlideOrder();
  return newId;
}
