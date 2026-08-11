/**
 * The chart package is the riskiest artefact this add-in produces: PowerPoint
 * rejects an entire deck rather than skipping a malformed chart part, so these
 * tests check structure and schema element order rather than just "it ran".
 */
import { strict as assert } from "node:assert";
import test from "node:test";
import { DOMParser } from "@xmldom/xmldom";
import { unzipSync, strFromU8 } from "fflate";
import { buildChartPptx, chartWorkbook, chartXml, validateChartSpec } from "../src/ppt/chart.ts";
import type { ChartSpec } from "../src/ppt/chart.ts";

const SLIDE = { widthPt: 960, heightPt: 540 };

const columnSpec: ChartSpec = {
  type: "column",
  title: "Revenue by region",
  categories: ["EMEA", "Americas", "APAC"],
  series: [
    { name: "FY24", values: [12.5, 18.2, 9.1] },
    { name: "FY25", values: [14.1, 19.9, 11.4] },
  ],
  dataLabels: true,
  numberFormat: "#,##0.0",
};

function parse(xml: string): Document {
  const doc = new DOMParser().parseFromString(xml, "application/xml") as unknown as Document;
  return doc;
}

function localNames(parent: Element): string[] {
  return Array.from(parent.childNodes)
    .filter((n) => n.nodeType === 1)
    .map((n) => (n as Element).localName ?? "");
}

function firstByLocalName(doc: Document | Element, name: string): Element {
  const all = Array.from((doc as Element).getElementsByTagName("*"));
  const found = all.find((e) => (e as Element).localName === name);
  assert.ok(found, `expected a <${name}> element`);
  return found as Element;
}

test("package contains every part PowerPoint requires", () => {
  const pkg = unzipSync(buildChartPptx(columnSpec, SLIDE));
  for (const part of [
    "[Content_Types].xml",
    "_rels/.rels",
    "ppt/presentation.xml",
    "ppt/_rels/presentation.xml.rels",
    "ppt/presProps.xml",
    "ppt/theme/theme1.xml",
    "ppt/slideMasters/slideMaster1.xml",
    "ppt/slideMasters/_rels/slideMaster1.xml.rels",
    "ppt/slideLayouts/slideLayout1.xml",
    "ppt/slideLayouts/_rels/slideLayout1.xml.rels",
    "ppt/slides/slide1.xml",
    "ppt/slides/_rels/slide1.xml.rels",
    "ppt/charts/chart1.xml",
    "ppt/charts/_rels/chart1.xml.rels",
    "ppt/embeddings/data1.xlsx",
  ]) {
    assert.ok(pkg[part], `missing part: ${part}`);
  }
});

test("every XML part is well formed", () => {
  const pkg = unzipSync(buildChartPptx(columnSpec, SLIDE));
  for (const [name, bytes] of Object.entries(pkg)) {
    if (!name.endsWith(".xml") && !name.endsWith(".rels")) continue;
    const doc = parse(strFromU8(bytes));
    assert.ok(doc.documentElement, `${name} did not parse`);
    assert.equal(
      Array.from(doc.getElementsByTagName("parsererror")).length,
      0,
      `${name} reported a parse error`
    );
  }
});

test("content types declare an override for every xml part and a default for xlsx", () => {
  const pkg = unzipSync(buildChartPptx(columnSpec, SLIDE));
  const types = parse(strFromU8(pkg["[Content_Types].xml"]));
  const overrides = Array.from(types.getElementsByTagName("Override")).map((o) =>
    (o as Element).getAttribute("PartName")
  );
  assert.ok(overrides.includes("/ppt/charts/chart1.xml"));
  assert.ok(overrides.includes("/ppt/slides/slide1.xml"));

  const defaults = Array.from(types.getElementsByTagName("Default")).map((d) =>
    (d as Element).getAttribute("Extension")
  );
  assert.ok(defaults.includes("xlsx"), "embedded workbook needs a Default content type");
});

test("the slide references the chart part by the relationship id in its rels", () => {
  const pkg = unzipSync(buildChartPptx(columnSpec, SLIDE));
  const slide = parse(strFromU8(pkg["ppt/slides/slide1.xml"]));
  const chartRef = firstByLocalName(slide, "chart");
  const relId =
    chartRef.getAttribute("r:id") ??
    chartRef.getAttribute("id") ??
    "";
  assert.ok(relId, "chart reference carries no r:id");

  const rels = parse(strFromU8(pkg["ppt/slides/_rels/slide1.xml.rels"]));
  const ids = Array.from(rels.getElementsByTagName("Relationship")).map((r) => (r as Element).getAttribute("Id"));
  assert.ok(ids.includes(relId), `slide rels do not declare ${relId}`);
});

test("bar series children follow the schema's fixed order", () => {
  // CT_BarSer: idx, order, tx, spPr, invertIfNegative, dLbls, cat, val.
  // Getting this wrong makes PowerPoint declare the whole deck unreadable.
  const doc = parse(chartXml(columnSpec));
  const ser = firstByLocalName(doc, "ser");
  const names = localNames(ser);
  const expected = ["idx", "order", "tx", "spPr", "invertIfNegative", "dLbls", "cat", "val"];
  assert.deepEqual(names, expected);
});

test("line series put smooth after val, and pie series omit axis ids", () => {
  const line = parse(chartXml({ ...columnSpec, type: "line" }));
  const lineNames = localNames(firstByLocalName(line, "ser"));
  assert.deepEqual(lineNames, ["idx", "order", "tx", "spPr", "marker", "dLbls", "cat", "val", "smooth"]);

  const pie = parse(chartXml({ ...columnSpec, type: "pie" }));
  const axIds = Array.from(pie.getElementsByTagName("*")).filter((e) => (e as Element).localName === "axId");
  assert.equal(axIds.length, 0, "a pie chart has no axes");
});

test("series are filled from the theme, never with literal hex", () => {
  const xml = chartXml(columnSpec);
  assert.match(xml, /schemeClr val="accent1"/);
  assert.match(xml, /schemeClr val="accent2"/);
  // A literal srgbClr in a series fill would ignore the destination theme.
  const seriesFills = xml.match(/<c:spPr>.*?<\/c:spPr>/gs) ?? [];
  for (const fill of seriesFills) {
    assert.doesNotMatch(fill, /srgbClr/, "series fills must use theme colours");
  }
});

test("cached values and the embedded workbook agree", () => {
  const workbook = unzipSync(chartWorkbook(columnSpec));
  const sheet = strFromU8(workbook["xl/worksheets/sheet1.xml"]);
  // Header row carries the series names, column A the categories.
  assert.match(sheet, /<t xml:space="preserve">FY24<\/t>/);
  assert.match(sheet, /<t xml:space="preserve">EMEA<\/t>/);
  assert.match(sheet, /<c r="B2"><v>12.5<\/v><\/c>/);

  const chart = chartXml(columnSpec);
  assert.match(chart, /Sheet1!\$A\$2:\$A\$4/);
  assert.match(chart, /Sheet1!\$B\$2:\$B\$4/);
  assert.match(chart, /<c:v>12\.5<\/c:v>/);
});

test("validation rejects specs PowerPoint would choke on", () => {
  assert.match(validateChartSpec({ ...columnSpec, categories: [] }) ?? "", /categories/);
  assert.match(
    validateChartSpec({ ...columnSpec, series: [{ name: "x", values: [1] }] }) ?? "",
    /1 values but there are 3 categories/
  );
  assert.match(
    validateChartSpec({ ...columnSpec, type: "scatter" }) ?? "",
    /numeric category values/
  );
  assert.equal(validateChartSpec(columnSpec), null);
});

test("a chart with speaker notes carries a notes slide and a notes master", () => {
  const pkg = unzipSync(buildChartPptx({ ...columnSpec, notes: "Walk through EMEA first." }, SLIDE));
  assert.ok(pkg["ppt/notesSlides/notesSlide1.xml"]);
  assert.ok(pkg["ppt/notesMasters/notesMaster1.xml"]);

  const presentation = parse(strFromU8(pkg["ppt/presentation.xml"]));
  const children = localNames(presentation.documentElement as unknown as Element);
  // Schema order: sldMasterIdLst, notesMasterIdLst, sldIdLst, sldSz, notesSz.
  assert.deepEqual(children, ["sldMasterIdLst", "notesMasterIdLst", "sldIdLst", "sldSz", "notesSz"]);
});

test("text is escaped rather than injected", () => {
  const spec: ChartSpec = {
    ...columnSpec,
    title: 'Q1 "growth" & <risk>',
    categories: ["A & B", "C<D", "E"],
  };
  const xml = chartXml(spec);
  assert.ok(!xml.includes("<risk>"), "raw markup leaked into the chart part");
  assert.match(xml, /Q1 &quot;growth&quot; &amp; &lt;risk&gt;/);
  assert.match(xml, /A &amp; B/);
  // And the result still parses.
  assert.ok(parse(xml).documentElement);
});
