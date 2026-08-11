/**
 * A minimal but valid single-slide .pptx, assembled in the browser.
 *
 * Office.js cannot create a chart in PowerPoint and offers no OOXML coercion
 * on setSelectedDataAsync, so the only route to a *native* chart is to build a
 * presentation part around it and hand that to insertSlidesFromBase64
 * (TOOL-3). The same shell carries anything else that has no live API.
 *
 * The theme here is deliberately plain: slides are inserted with
 * `useDestinationTheme`, so the host deck's theme replaces it. It exists only
 * because a presentation package without one is invalid.
 */
import { NS, REL_TYPE, XML_DECL, relsXml, xesc, zip } from "../lib/ooxml.ts";

export interface ShellOptions {
  /** Shape XML placed inside the slide's <p:spTree>. */
  slideBody: string;
  /** Relationships the slide part needs, beyond its layout. */
  slideRels?: Array<{ id: string; type: string; target: string }>;
  /** Extra parts keyed by package path. */
  parts?: Record<string, Uint8Array | string>;
  /** Extra <Override> entries for [Content_Types].xml. */
  overrides?: Array<{ part: string; type: string }>;
  /** Extra <Default> entries, e.g. the xlsx extension for embedded chart data. */
  defaults?: Array<{ ext: string; type: string }>;
  /** Speaker notes for the slide. */
  notes?: string;
  widthEmu?: number;
  heightEmu?: number;
}

const CT = {
  presentation: "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
  slideMaster: "application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml",
  slideLayout: "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml",
  slide: "application/vnd.openxmlformats-officedocument.presentationml.slide+xml",
  notesSlide: "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml",
  notesMaster: "application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml",
  presProps: "application/vnd.openxmlformats-officedocument.presentationml.presProps+xml",
  theme: "application/vnd.openxmlformats-officedocument.theme+xml",
  chart: "application/vnd.openxmlformats-officedocument.drawingml.chart+xml",
  xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
} as const;

export const CONTENT_TYPES = CT;

const EMPTY_SP_TREE =
  `<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
  `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>` +
  `<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>`;

const CLR_MAP =
  `<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" ` +
  `accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>`;

function theme(): string {
  const accents = ["4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47"];
  const fill =
    `<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>` +
    `<a:solidFill><a:schemeClr val="phClr"><a:lumMod val="110000"/></a:schemeClr></a:solidFill>` +
    `<a:solidFill><a:schemeClr val="phClr"><a:lumMod val="90000"/></a:schemeClr></a:solidFill>`;
  const line =
    `<a:ln w="6350" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>` +
    `<a:ln w="12700" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>` +
    `<a:ln w="19050" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>`;
  const effect = `<a:effectStyle><a:effectLst/></a:effectStyle>`.repeat(3);
  return (
    XML_DECL +
    `<a:theme xmlns:a="${NS.a}" name="Office"><a:themeElements>` +
    `<a:clrScheme name="Office">` +
    `<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>` +
    `<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>` +
    `<a:dk2><a:srgbClr val="44546A"/></a:dk2>` +
    `<a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>` +
    accents.map((hex, i) => `<a:accent${i + 1}><a:srgbClr val="${hex}"/></a:accent${i + 1}>`).join("") +
    `<a:hlink><a:srgbClr val="0563C1"/></a:hlink>` +
    `<a:folHlink><a:srgbClr val="954F72"/></a:folHlink>` +
    `</a:clrScheme>` +
    `<a:fontScheme name="Office">` +
    `<a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>` +
    `<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>` +
    `</a:fontScheme>` +
    `<a:fmtScheme name="Office">` +
    `<a:fillStyleLst>${fill}</a:fillStyleLst>` +
    `<a:lnStyleLst>${line}</a:lnStyleLst>` +
    `<a:effectStyleLst>${effect}</a:effectStyleLst>` +
    `<a:bgFillStyleLst>${fill}</a:bgFillStyleLst>` +
    `</a:fmtScheme>` +
    `</a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>`
  );
}

function notesSlideXml(text: string): string {
  const paras = text
    .split(/\r?\n/)
    .map((line) => `<a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>${xesc(line)}</a:t></a:r></a:p>`)
    .join("");
  return (
    XML_DECL +
    `<p:notes xmlns:a="${NS.a}" xmlns:r="${NS.r}" xmlns:p="${NS.p}"><p:cSld><p:spTree>${EMPTY_SP_TREE}` +
    `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes Placeholder 1"/>` +
    `<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>` +
    `<p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>` +
    `<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>${paras || "<a:p/>"}</p:txBody></p:sp>` +
    `</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>`
  );
}

function notesMasterXml(): string {
  return (
    XML_DECL +
    `<p:notesMaster xmlns:a="${NS.a}" xmlns:r="${NS.r}" xmlns:p="${NS.p}">` +
    `<p:cSld><p:spTree>${EMPTY_SP_TREE}</p:spTree></p:cSld>${CLR_MAP}` +
    `<p:notesStyle/></p:notesMaster>`
  );
}

/**
 * Builds the package and returns it as raw bytes. Callers base64-encode for
 * insertSlidesFromBase64.
 */
export function buildSingleSlidePptx(opts: ShellOptions): Uint8Array {
  const cx = opts.widthEmu ?? 12192000;
  const cy = opts.heightEmu ?? 6858000;
  const hasNotes = typeof opts.notes === "string" && opts.notes.trim().length > 0;

  const parts: Record<string, Uint8Array | string> = { ...(opts.parts ?? {}) };

  parts["_rels/.rels"] = relsXml([
    { id: "rId1", type: REL_TYPE.officeDocument, target: "ppt/presentation.xml" },
  ]);

  const presRels: Array<{ id: string; type: string; target: string }> = [
    { id: "rId1", type: REL_TYPE.slideMaster, target: "slideMasters/slideMaster1.xml" },
    { id: "rId2", type: REL_TYPE.slide, target: "slides/slide1.xml" },
    { id: "rId3", type: REL_TYPE.presProps, target: "presProps.xml" },
    { id: "rId4", type: REL_TYPE.theme, target: "theme/theme1.xml" },
  ];
  if (hasNotes) {
    presRels.push({ id: "rId5", type: REL_TYPE.notesMaster, target: "notesMasters/notesMaster1.xml" });
  }

  parts["ppt/presentation.xml"] =
    XML_DECL +
    `<p:presentation xmlns:a="${NS.a}" xmlns:r="${NS.r}" xmlns:p="${NS.p}">` +
    `<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>` +
    (hasNotes ? `<p:notesMasterIdLst><p:notesMasterId r:id="rId5"/></p:notesMasterIdLst>` : "") +
    `<p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst>` +
    `<p:sldSz cx="${cx}" cy="${cy}"/><p:notesSz cx="6858000" cy="9144000"/>` +
    `</p:presentation>`;
  parts["ppt/_rels/presentation.xml.rels"] = relsXml(presRels);

  parts["ppt/presProps.xml"] =
    XML_DECL + `<p:presentationPr xmlns:a="${NS.a}" xmlns:r="${NS.r}" xmlns:p="${NS.p}"/>`;

  parts["ppt/theme/theme1.xml"] = theme();

  parts["ppt/slideMasters/slideMaster1.xml"] =
    XML_DECL +
    `<p:sldMaster xmlns:a="${NS.a}" xmlns:r="${NS.r}" xmlns:p="${NS.p}">` +
    `<p:cSld><p:spTree>${EMPTY_SP_TREE}</p:spTree></p:cSld>${CLR_MAP}` +
    `<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>` +
    `</p:sldMaster>`;
  parts["ppt/slideMasters/_rels/slideMaster1.xml.rels"] = relsXml([
    { id: "rId1", type: REL_TYPE.slideLayout, target: "../slideLayouts/slideLayout1.xml" },
    { id: "rId2", type: REL_TYPE.theme, target: "../theme/theme1.xml" },
  ]);

  parts["ppt/slideLayouts/slideLayout1.xml"] =
    XML_DECL +
    `<p:sldLayout xmlns:a="${NS.a}" xmlns:r="${NS.r}" xmlns:p="${NS.p}" type="blank" preserve="1">` +
    `<p:cSld name="Blank"><p:spTree>${EMPTY_SP_TREE}</p:spTree></p:cSld>` +
    `<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`;
  parts["ppt/slideLayouts/_rels/slideLayout1.xml.rels"] = relsXml([
    { id: "rId1", type: REL_TYPE.slideMaster, target: "../slideMasters/slideMaster1.xml" },
  ]);

  parts["ppt/slides/slide1.xml"] =
    XML_DECL +
    `<p:sld xmlns:a="${NS.a}" xmlns:r="${NS.r}" xmlns:p="${NS.p}">` +
    `<p:cSld><p:spTree>${EMPTY_SP_TREE}${opts.slideBody}</p:spTree></p:cSld>` +
    `<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;

  const slideRels: Array<{ id: string; type: string; target: string }> = [
    { id: "rIdLayout", type: REL_TYPE.slideLayout, target: "../slideLayouts/slideLayout1.xml" },
    ...(opts.slideRels ?? []),
  ];
  if (hasNotes) {
    slideRels.push({ id: "rIdNotes", type: REL_TYPE.notesSlide, target: "../notesSlides/notesSlide1.xml" });
  }
  parts["ppt/slides/_rels/slide1.xml.rels"] = relsXml(slideRels);

  if (hasNotes) {
    parts["ppt/notesSlides/notesSlide1.xml"] = notesSlideXml(opts.notes!);
    parts["ppt/notesSlides/_rels/notesSlide1.xml.rels"] = relsXml([
      { id: "rId1", type: REL_TYPE.notesMaster, target: "../notesMasters/notesMaster1.xml" },
      { id: "rId2", type: REL_TYPE.slide, target: "../slides/slide1.xml" },
    ]);
    parts["ppt/notesMasters/notesMaster1.xml"] = notesMasterXml();
    parts["ppt/notesMasters/_rels/notesMaster1.xml.rels"] = relsXml([
      { id: "rId1", type: REL_TYPE.theme, target: "../theme/theme1.xml" },
    ]);
  }

  const defaults = [
    { ext: "rels", type: "application/vnd.openxmlformats-package.relationships+xml" },
    { ext: "xml", type: "application/xml" },
    ...(opts.defaults ?? []),
  ];
  const overrides = [
    { part: "/ppt/presentation.xml", type: CT.presentation },
    { part: "/ppt/presProps.xml", type: CT.presProps },
    { part: "/ppt/theme/theme1.xml", type: CT.theme },
    { part: "/ppt/slideMasters/slideMaster1.xml", type: CT.slideMaster },
    { part: "/ppt/slideLayouts/slideLayout1.xml", type: CT.slideLayout },
    { part: "/ppt/slides/slide1.xml", type: CT.slide },
    ...(hasNotes
      ? [
          { part: "/ppt/notesSlides/notesSlide1.xml", type: CT.notesSlide },
          { part: "/ppt/notesMasters/notesMaster1.xml", type: CT.notesMaster },
        ]
      : []),
    ...(opts.overrides ?? []),
  ];

  parts["[Content_Types].xml"] =
    XML_DECL +
    `<Types xmlns="${NS.ct}">` +
    defaults.map((d) => `<Default Extension="${d.ext}" ContentType="${d.type}"/>`).join("") +
    overrides.map((o) => `<Override PartName="${o.part}" ContentType="${o.type}"/>`).join("") +
    `</Types>`;

  return zip(parts);
}
