/**
 * AGENT-3: PDF, XLSX, CSV, pasted text and URLs.
 *
 * Everything is converted to text in the pane. Images are passed through as
 * image blocks when the selected model reports image support; otherwise they
 * are refused with a reason rather than silently dropped.
 */
import { parseXml, tags, textOf, unzip } from "../lib/ooxml.ts";
import { colLetter } from "../lib/ooxml.ts";
import { bytesToBase64, formatBytes, truncate, uid } from "../lib/util.ts";
import { store } from "../lib/store.ts";

export interface Attachment {
  id: string;
  name: string;
  kind: "text" | "table" | "pdf" | "image" | "url";
  /** Extracted text, empty for images. */
  text: string;
  /** Set for images only. */
  image?: { mediaType: string; data: string };
  bytes: number;
  /** Non-fatal problems worth showing next to the chip. */
  warning?: string;
}

const MAX_TEXT_CHARS = 200_000;
const MAX_FILE_BYTES = 25 * 1024 * 1024;

export async function ingestFile(file: File): Promise<Attachment> {
  if (file.size > MAX_FILE_BYTES) {
    throw new Error(`${file.name} is ${formatBytes(file.size)} — the limit is ${formatBytes(MAX_FILE_BYTES)}.`);
  }

  const lower = file.name.toLowerCase();

  if (file.type.startsWith("image/")) {
    const data = bytesToBase64(new Uint8Array(await file.arrayBuffer()));
    return {
      id: uid("att_"),
      name: file.name,
      kind: "image",
      text: "",
      image: { mediaType: file.type, data },
      bytes: file.size,
    };
  }

  if (lower.endsWith(".pdf") || file.type === "application/pdf") {
    return ingestPdf(file);
  }

  if (lower.endsWith(".xlsx") || lower.endsWith(".xlsm")) {
    return ingestXlsx(file);
  }

  if (lower.endsWith(".csv") || lower.endsWith(".tsv") || file.type === "text/csv") {
    const text = await file.text();
    return {
      id: uid("att_"),
      name: file.name,
      kind: "table",
      text: clip(normaliseDelimited(text, lower.endsWith(".tsv") ? "\t" : ",")),
      bytes: file.size,
    };
  }

  // Anything else readable as text: markdown, json, code, plain text.
  const text = await file.text();
  // A control character outside tab/newline/CR means this decoded as mojibake
  // rather than text. Checking char codes avoids embedding literal control
  // characters in this source file.
  const head = text.slice(0, 2000);
  const binary = Array.from(head).some((ch) => {
    const code = ch.charCodeAt(0);
    return code < 9 || (code > 13 && code < 32);
  });
  if (binary) {
    throw new Error(`${file.name} does not look like a text, PDF, spreadsheet or image file.`);
  }
  return { id: uid("att_"), name: file.name, kind: "text", text: clip(text), bytes: file.size };
}

export function ingestPastedText(text: string, name = "Pasted text"): Attachment {
  return { id: uid("att_"), name, kind: "text", text: clip(text), bytes: text.length };
}

/* -------------------------------------------------------------------- pdf */

async function ingestPdf(file: File): Promise<Attachment> {
  // pdf.js is the single largest dependency here, so it is only pulled in when
  // someone actually attaches a PDF.
  const pdfjs = await import("pdfjs-dist");
  const worker = await import("pdfjs-dist/build/pdf.worker.mjs?url");
  pdfjs.GlobalWorkerOptions.workerSrc = worker.default;

  const doc = await pdfjs.getDocument({ data: new Uint8Array(await file.arrayBuffer()) }).promise;
  const pages: string[] = [];
  for (let n = 1; n <= doc.numPages; n++) {
    const page = await doc.getPage(n);
    const content = await page.getTextContent();
    const text = content.items
      .map((item) => ("str" in item ? item.str : ""))
      .join(" ")
      .replace(/\s+/g, " ")
      .trim();
    if (text) pages.push(`--- page ${n} ---\n${text}`);
  }
  await doc.destroy();

  const text = pages.join("\n\n");
  return {
    id: uid("att_"),
    name: file.name,
    kind: "pdf",
    text: clip(text),
    bytes: file.size,
    warning: text.trim() ? undefined : "No selectable text — this PDF is probably a scan, and there is no OCR here.",
  };
}

/* ------------------------------------------------------------------- xlsx */

/**
 * A deliberately small XLSX reader built on the zip and XML helpers already
 * present for template parsing. A full spreadsheet library would add hundreds
 * of kilobytes to the pane to read what amounts to a grid of strings.
 */
async function ingestXlsx(file: File): Promise<Attachment> {
  const pkg = unzip(new Uint8Array(await file.arrayBuffer()));

  const sharedXml = textOf(pkg, "xl/sharedStrings.xml");
  const shared = sharedXml
    ? tags(parseXml(sharedXml), "si").map((si) =>
        tags(si, "t")
          .map((t) => t.textContent ?? "")
          .join("")
      )
    : [];

  const workbookXml = textOf(pkg, "xl/workbook.xml");
  const relsById = new Map(
    (textOf(pkg, "xl/_rels/workbook.xml.rels")
      ? tags(parseXml(textOf(pkg, "xl/_rels/workbook.xml.rels")!), "Relationship")
      : []
    ).map((r) => [r.getAttribute("Id") ?? "", r.getAttribute("Target") ?? ""])
  );

  const sheets = workbookXml
    ? tags(parseXml(workbookXml), "sheet").map((s) => ({
        name: s.getAttribute("name") ?? "Sheet",
        target: relsById.get(s.getAttribute("r:id") ?? s.getAttributeNS(null, "id") ?? "") ?? "",
      }))
    : [];

  const out: string[] = [];
  for (const sheet of sheets.length ? sheets : [{ name: "Sheet1", target: "worksheets/sheet1.xml" }]) {
    const path = sheet.target.startsWith("/")
      ? sheet.target.slice(1)
      : `xl/${sheet.target.replace(/^\.\//, "")}`;
    const xml = textOf(pkg, path);
    if (!xml) continue;

    const rows: string[][] = [];
    for (const row of tags(parseXml(xml), "row")) {
      const cells: string[] = [];
      for (const c of tags(row, "c")) {
        const refAttr = c.getAttribute("r") ?? "";
        const column = columnIndex(refAttr);
        const type = c.getAttribute("t");
        let value = "";
        if (type === "s") {
          const idx = Number(tags(c, "v")[0]?.textContent ?? "-1");
          value = shared[idx] ?? "";
        } else if (type === "inlineStr") {
          value = tags(c, "t")
            .map((t) => t.textContent ?? "")
            .join("");
        } else {
          value = tags(c, "v")[0]?.textContent ?? "";
        }
        while (cells.length < column) cells.push("");
        cells[column] = value;
      }
      if (cells.some((v) => v !== "")) rows.push(cells);
    }

    if (!rows.length) continue;
    const width = Math.max(...rows.map((r) => r.length));
    out.push(
      `## ${sheet.name} (${rows.length} rows x ${width} columns)\n` +
        `${Array.from({ length: width }, (_, i) => colLetter(i + 1)).join("\t")}\n` +
        rows.map((r) => Array.from({ length: width }, (_, i) => r[i] ?? "").join("\t")).join("\n")
    );
  }

  return {
    id: uid("att_"),
    name: file.name,
    kind: "table",
    text: clip(out.join("\n\n")),
    bytes: file.size,
    warning: out.length ? undefined : "No cell data found — formulas without cached values read as empty.",
  };
}

function columnIndex(ref: string): number {
  const letters = /^([A-Z]+)/.exec(ref.toUpperCase())?.[1] ?? "A";
  let n = 0;
  for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

/* --------------------------------------------------------------------- url */

/**
 * URL fetch runs from the pane, so it only works against a CORS-permissive
 * target or through a proxy the user configures. That limit is stated in the
 * settings UI and repeated in the error here rather than hidden.
 */
export async function ingestUrl(url: string, signal?: AbortSignal): Promise<Attachment> {
  const proxy = store.settings.urlProxy.trim();
  const target = proxy ? proxy.replace("{url}", encodeURIComponent(url)) : url;

  let response: Response;
  try {
    response = await fetch(target, { signal, redirect: "follow" });
  } catch (err) {
    throw new Error(
      `Could not fetch ${url}: ${err instanceof Error ? err.message : String(err)}. ` +
        (proxy
          ? "Check the proxy URL in Settings."
          : "A task pane can only fetch sites that allow cross-origin requests. Set a fetch proxy in Settings to reach the rest.")
    );
  }
  if (!response.ok) throw new Error(`${url} returned ${response.status} ${response.statusText}.`);

  const contentType = response.headers.get("content-type") ?? "";
  if (contentType.includes("application/pdf")) {
    const blob = await response.blob();
    return ingestPdf(new File([blob], new URL(url).pathname.split("/").pop() || "document.pdf"));
  }

  const body = await response.text();
  const text = contentType.includes("html") ? htmlToText(body) : body;
  return {
    id: uid("att_"),
    name: url,
    kind: "url",
    text: clip(text),
    bytes: body.length,
  };
}

/** Strips markup without pulling in a parser we would then have to sanitize. */
function htmlToText(html: string): string {
  const doc = new DOMParser().parseFromString(html, "text/html");
  doc.querySelectorAll("script,style,noscript,svg,nav,footer,header,form").forEach((n) => n.remove());
  const main = doc.querySelector("main,article") ?? doc.body;
  return (main?.textContent ?? "")
    .split("\n")
    .map((line) => line.trim())
    .filter(Boolean)
    .join("\n");
}

/* ------------------------------------------------------------------ shared */

function clip(text: string): string {
  return text.length <= MAX_TEXT_CHARS
    ? text
    : `${text.slice(0, MAX_TEXT_CHARS)}\n\n…[truncated at ${MAX_TEXT_CHARS.toLocaleString()} characters]`;
}

function normaliseDelimited(text: string, delimiter: string): string {
  return delimiter === "," ? text : text.split(delimiter).join("\t");
}

/** The block that actually goes into the message. */
export function attachmentPrompt(attachment: Attachment): string {
  return (
    `<attachment name="${attachment.name}" type="${attachment.kind}">\n` +
    `${attachment.text}\n` +
    `</attachment>`
  );
}

export function attachmentLabel(attachment: Attachment): string {
  return `${truncate(attachment.name, 28)} · ${formatBytes(attachment.bytes)}`;
}
