/**
 * Native chart generation (TOOL-3).
 *
 * Produces a real DrawingML chart part plus the embedded workbook PowerPoint
 * expects behind "Edit Data", wrapped in a single-slide package that
 * insertSlidesFromBase64 can take. Series are filled with theme colours
 * (`schemeClr accent1..6`) rather than literal hex, so a chart adopts the
 * destination deck's palette the moment it lands.
 */
import { NS, REL_TYPE, XML_DECL, colLetter, ptToEmu, relsXml, xesc, zip } from "../lib/ooxml.ts";
import { CONTENT_TYPES, buildSingleSlidePptx } from "./pptx-shell.ts";

export type ChartType =
  | "column"
  | "bar"
  | "stackedColumn"
  | "stackedBar"
  | "line"
  | "area"
  | "pie"
  | "doughnut"
  | "scatter";

export interface ChartSeries {
  name: string;
  values: number[];
}

export interface ChartSpec {
  type: ChartType;
  title?: string;
  /** Category labels. For scatter these are read as numeric x values. */
  categories: string[];
  series: ChartSeries[];
  legend?: boolean;
  dataLabels?: boolean;
  /** Excel-style number format for values, e.g. "#,##0" or "0.0%". */
  numberFormat?: string;
  /** Slide-relative frame in points. */
  frame?: { left: number; top: number; width: number; height: number };
  notes?: string;
}

const CAT_AX = 111111111;
const VAL_AX = 222222222;
const X_AX = 333333333;

const SHEET = "Sheet1";

function ref(col: number, row1: number, row2 = row1): string {
  const c = colLetter(col);
  return row1 === row2 ? `${SHEET}!$${c}$${row1}` : `${SHEET}!$${c}$${row1}:$${c}$${row2}`;
}

function strRef(formula: string, values: string[]): string {
  return (
    `<c:strRef><c:f>${xesc(formula)}</c:f><c:strCache><c:ptCount val="${values.length}"/>` +
    values.map((v, i) => `<c:pt idx="${i}"><c:v>${xesc(v)}</c:v></c:pt>`).join("") +
    `</c:strCache></c:strRef>`
  );
}

function numRef(formula: string, values: number[], format: string): string {
  return (
    `<c:numRef><c:f>${xesc(formula)}</c:f><c:numCache><c:formatCode>${xesc(format)}</c:formatCode>` +
    `<c:ptCount val="${values.length}"/>` +
    values
      .map((v, i) => (Number.isFinite(v) ? `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>` : ""))
      .join("") +
    `</c:numCache></c:numRef>`
  );
}

function seriesFill(index: number): string {
  return `<c:spPr><a:solidFill><a:schemeClr val="accent${(index % 6) + 1}"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr>`;
}

function seriesLine(index: number): string {
  return `<c:spPr><a:ln w="28575" cap="rnd"><a:solidFill><a:schemeClr val="accent${(index % 6) + 1}"/></a:solidFill><a:round/></a:ln><a:effectLst/></c:spPr>`;
}

function dataLabels(on: boolean, format: string): string {
  if (!on) return `<c:dLbls><c:delete val="1"/></c:dLbls>`;
  return (
    `<c:dLbls><c:numFmt formatCode="${xesc(format)}" sourceLinked="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>` +
    `<c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/>` +
    `<c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>`
  );
}

function titleBlock(title?: string): string {
  if (!title) return `<c:autoTitleDeleted val="1"/>`;
  return (
    `<c:title><c:tx><c:rich><a:bodyPr rot="0" spcFirstLastPara="1" vertOverflow="ellipsis" vert="horz" wrap="square" anchor="ctr" anchorCtr="1"/>` +
    `<a:lstStyle/><a:p><a:pPr><a:defRPr sz="1400" b="0"/></a:pPr>` +
    `<a:r><a:rPr lang="en-US"/><a:t>${xesc(title)}</a:t></a:r></a:p></c:rich></c:tx>` +
    `<c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>`
  );
}

function catAxis(format: string, horizontal: boolean): string {
  return (
    `<c:catAx><c:axId val="${CAT_AX}"/><c:scaling><c:orientation val="minMax"/></c:scaling>` +
    `<c:delete val="0"/><c:axPos val="${horizontal ? "l" : "b"}"/>` +
    `<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/>` +
    `<c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>` +
    `<c:crossAx val="${VAL_AX}"/><c:crosses val="autoZero"/><c:auto val="1"/>` +
    `<c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>` +
    valAxis(format, horizontal)
  );
}

function valAxis(format: string, horizontal: boolean): string {
  return (
    `<c:valAx><c:axId val="${VAL_AX}"/><c:scaling><c:orientation val="minMax"/></c:scaling>` +
    `<c:delete val="0"/><c:axPos val="${horizontal ? "b" : "l"}"/><c:majorGridlines/>` +
    `<c:numFmt formatCode="${xesc(format)}" sourceLinked="0"/><c:majorTickMark val="none"/>` +
    `<c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>` +
    `<c:crossAx val="${CAT_AX}"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>`
  );
}

function scatterAxes(format: string): string {
  return (
    `<c:valAx><c:axId val="${X_AX}"/><c:scaling><c:orientation val="minMax"/></c:scaling>` +
    `<c:delete val="0"/><c:axPos val="b"/><c:numFmt formatCode="General" sourceLinked="1"/>` +
    `<c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>` +
    `<c:crossAx val="${VAL_AX}"/><c:crosses val="autoZero"/><c:crossBetween val="midCat"/></c:valAx>` +
    `<c:valAx><c:axId val="${VAL_AX}"/><c:scaling><c:orientation val="minMax"/></c:scaling>` +
    `<c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/>` +
    `<c:numFmt formatCode="${xesc(format)}" sourceLinked="0"/><c:majorTickMark val="none"/>` +
    `<c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>` +
    `<c:crossAx val="${X_AX}"/><c:crosses val="autoZero"/><c:crossBetween val="midCat"/></c:valAx>`
  );
}

function plotArea(spec: ChartSpec): string {
  const fmt = spec.numberFormat || "General";
  const rows = spec.categories.length;
  const catRef = strRef(ref(1, 2, rows + 1), spec.categories);
  const labels = dataLabels(spec.dataLabels ?? false, fmt);

  // <c:ser> child order is fixed by the schema; getting it wrong makes
  // PowerPoint declare the whole deck unreadable rather than skip the chart.
  const bodyFor = (i: number, s: ChartSeries) => ({
    head:
      `<c:idx val="${i}"/><c:order val="${i}"/>` +
      `<c:tx>${strRef(ref(i + 2, 1), [s.name])}</c:tx>`,
    cat: `<c:cat>${catRef}</c:cat>`,
    val: `<c:val>${numRef(ref(i + 2, 2, rows + 1), s.values, fmt)}</c:val>`,
  });

  switch (spec.type) {
    case "column":
    case "bar":
    case "stackedColumn":
    case "stackedBar": {
      const horizontal = spec.type === "bar" || spec.type === "stackedBar";
      const stacked = spec.type === "stackedColumn" || spec.type === "stackedBar";
      const ser = spec.series
        .map((s, i) => {
          const b = bodyFor(i, s);
          return (
            `<c:ser>${b.head}${seriesFill(i)}<c:invertIfNegative val="0"/>${labels}${b.cat}${b.val}</c:ser>`
          );
        })
        .join("");
      return (
        `<c:plotArea><c:layout/><c:barChart><c:barDir val="${horizontal ? "bar" : "col"}"/>` +
        `<c:grouping val="${stacked ? "stacked" : "clustered"}"/><c:varyColors val="0"/>` +
        ser +
        `<c:gapWidth val="${stacked ? 60 : 90}"/><c:overlap val="${stacked ? 100 : -20}"/>` +
        `<c:axId val="${CAT_AX}"/><c:axId val="${VAL_AX}"/></c:barChart>` +
        catAxis(fmt, horizontal) +
        `</c:plotArea>`
      );
    }
    case "line": {
      const ser = spec.series
        .map((s, i) => {
          const b = bodyFor(i, s);
          return (
            `<c:ser>${b.head}${seriesLine(i)}<c:marker><c:symbol val="none"/></c:marker>` +
            `${labels}${b.cat}${b.val}<c:smooth val="0"/></c:ser>`
          );
        })
        .join("");
      return (
        `<c:plotArea><c:layout/><c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>` +
        ser +
        `<c:marker val="1"/><c:axId val="${CAT_AX}"/><c:axId val="${VAL_AX}"/></c:lineChart>` +
        catAxis(fmt, false) +
        `</c:plotArea>`
      );
    }
    case "area": {
      const ser = spec.series
        .map((s, i) => {
          const b = bodyFor(i, s);
          return `<c:ser>${b.head}${seriesFill(i)}${labels}${b.cat}${b.val}</c:ser>`;
        })
        .join("");
      return (
        `<c:plotArea><c:layout/><c:areaChart><c:grouping val="standard"/><c:varyColors val="0"/>` +
        ser +
        `<c:axId val="${CAT_AX}"/><c:axId val="${VAL_AX}"/></c:areaChart>` +
        catAxis(fmt, false) +
        `</c:plotArea>`
      );
    }
    case "pie":
    case "doughnut": {
      // Only the first series is plotted; a pie has no second dimension.
      const s = spec.series[0] ?? { name: "Series 1", values: [] };
      const b = bodyFor(0, s);
      const points = spec.categories
        .map(
          (_, i) =>
            `<c:dPt><c:idx val="${i}"/><c:bubble3D val="0"/>` +
            `<c:spPr><a:solidFill><a:schemeClr val="accent${(i % 6) + 1}"/></a:solidFill>` +
            `<a:ln w="19050"><a:solidFill><a:schemeClr val="lt1"/></a:solidFill></a:ln></c:spPr></c:dPt>`
        )
        .join("");
      const el = spec.type === "pie" ? "pieChart" : "doughnutChart";
      return (
        `<c:plotArea><c:layout/><c:${el}><c:varyColors val="1"/>` +
        `<c:ser>${b.head}${points}${labels}${b.cat}${b.val}</c:ser>` +
        `<c:firstSliceAng val="0"/>` +
        (spec.type === "doughnut" ? `<c:holeSize val="55"/>` : "") +
        `</c:${el}></c:plotArea>`
      );
    }
    case "scatter": {
      const xs = spec.categories.map((c) => Number(c));
      const ser = spec.series
        .map((s, i) => {
          const head =
            `<c:idx val="${i}"/><c:order val="${i}"/><c:tx>${strRef(ref(i + 2, 1), [s.name])}</c:tx>`;
          return (
            `<c:ser>${head}${seriesLine(i)}<c:marker><c:symbol val="circle"/><c:size val="6"/>` +
            `<c:spPr><a:solidFill><a:schemeClr val="accent${(i % 6) + 1}"/></a:solidFill></c:spPr></c:marker>` +
            `${labels}` +
            `<c:xVal>${numRef(ref(1, 2, xs.length + 1), xs, "General")}</c:xVal>` +
            `<c:yVal>${numRef(ref(i + 2, 2, xs.length + 1), s.values, fmt)}</c:yVal>` +
            `<c:smooth val="0"/></c:ser>`
          );
        })
        .join("");
      return (
        `<c:plotArea><c:layout/><c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>` +
        ser +
        `<c:axId val="${X_AX}"/><c:axId val="${VAL_AX}"/></c:scatterChart>` +
        scatterAxes(fmt) +
        `</c:plotArea>`
      );
    }
  }
}

export function chartXml(spec: ChartSpec): string {
  const legend = spec.legend ?? (spec.series.length > 1 || spec.type === "pie" || spec.type === "doughnut");
  return (
    XML_DECL +
    `<c:chartSpace xmlns:c="${NS.c}" xmlns:a="${NS.a}" xmlns:r="${NS.r}">` +
    `<c:date1904 val="0"/><c:lang val="en-US"/><c:roundedCorners val="0"/><c:chart>` +
    titleBlock(spec.title) +
    plotArea(spec) +
    (legend ? `<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>` : "") +
    `<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>` +
    `<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>` +
    `<c:externalData r:id="rIdData"><c:autoUpdate val="0"/></c:externalData>` +
    `</c:chartSpace>`
  );
}

/**
 * The workbook PowerPoint opens from "Edit Data". Inline strings keep it to
 * four parts — no shared string table to keep in sync.
 */
export function chartWorkbook(spec: ChartSpec): Uint8Array {
  const cell = (r: string, v: string | number) =>
    typeof v === "number"
      ? Number.isFinite(v)
        ? `<c r="${r}"><v>${v}</v></c>`
        : `<c r="${r}"/>`
      : `<c r="${r}" t="inlineStr"><is><t xml:space="preserve">${xesc(v)}</t></is></c>`;

  const rows: string[] = [];
  rows.push(
    `<row r="1">` + spec.series.map((s, i) => cell(`${colLetter(i + 2)}1`, s.name)).join("") + `</row>`
  );
  spec.categories.forEach((cat, r) => {
    const rowNum = r + 2;
    rows.push(
      `<row r="${rowNum}">` +
        cell(`A${rowNum}`, cat) +
        spec.series.map((s, i) => cell(`${colLetter(i + 2)}${rowNum}`, s.values[r] ?? NaN)).join("") +
        `</row>`
    );
  });

  return zip({
    "[Content_Types].xml":
      XML_DECL +
      `<Types xmlns="${NS.ct}">` +
      `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
      `<Default Extension="xml" ContentType="application/xml"/>` +
      `<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>` +
      `<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>` +
      `<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>` +
      `</Types>`,
    "_rels/.rels": relsXml([
      { id: "rId1", type: REL_TYPE.officeDocument, target: "xl/workbook.xml" },
    ]),
    "xl/workbook.xml":
      XML_DECL +
      `<workbook xmlns="${NS.s}" xmlns:r="${NS.r}">` +
      `<sheets><sheet name="${SHEET}" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    "xl/_rels/workbook.xml.rels": relsXml([
      {
        id: "rId1",
        type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
        target: "worksheets/sheet1.xml",
      },
      {
        id: "rId2",
        type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles",
        target: "styles.xml",
      },
    ]),
    "xl/styles.xml":
      XML_DECL +
      `<styleSheet xmlns="${NS.s}">` +
      `<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>` +
      `<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>` +
      `<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>` +
      `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>` +
      `<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>` +
      `</styleSheet>`,
    "xl/worksheets/sheet1.xml":
      XML_DECL + `<worksheet xmlns="${NS.s}"><sheetData>${rows.join("")}</sheetData></worksheet>`,
  });
}

export function validateChartSpec(spec: ChartSpec): string | null {
  if (!spec.categories?.length) return "categories must contain at least one label";
  if (!spec.series?.length) return "series must contain at least one series";
  for (const s of spec.series) {
    if (s.values.length !== spec.categories.length) {
      return `series "${s.name}" has ${s.values.length} values but there are ${spec.categories.length} categories`;
    }
  }
  if (spec.type === "scatter" && spec.categories.some((c) => !Number.isFinite(Number(c)))) {
    return "scatter charts need numeric category values to use as x coordinates";
  }
  if (spec.series.length > 12) return "charts are limited to 12 series";
  if (spec.categories.length > 250) return "charts are limited to 250 categories";
  return null;
}

/**
 * The complete deliverable: a one-slide presentation whose only content is the
 * chart, ready for `presentation.insertSlidesFromBase64(..., { formatting:
 * "UseDestinationTheme" })`.
 */
export function buildChartPptx(
  spec: ChartSpec,
  slide: { widthPt: number; heightPt: number }
): Uint8Array {
  const invalid = validateChartSpec(spec);
  if (invalid) throw new Error(invalid);

  const frame = spec.frame ?? {
    left: slide.widthPt * 0.08,
    top: slide.heightPt * (spec.title ? 0.2 : 0.12),
    width: slide.widthPt * 0.84,
    height: slide.heightPt * (spec.title ? 0.68 : 0.76),
  };

  const graphicFrame =
    `<p:graphicFrame><p:nvGraphicFramePr>` +
    `<p:cNvPr id="2" name="Chart"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>` +
    `<p:xfrm><a:off x="${ptToEmu(frame.left)}" y="${ptToEmu(frame.top)}"/>` +
    `<a:ext cx="${ptToEmu(frame.width)}" cy="${ptToEmu(frame.height)}"/></p:xfrm>` +
    `<a:graphic><a:graphicData uri="${NS.c}">` +
    `<c:chart xmlns:c="${NS.c}" xmlns:r="${NS.r}" r:id="rIdChart"/>` +
    `</a:graphicData></a:graphic></p:graphicFrame>`;

  return buildSingleSlidePptx({
    widthEmu: ptToEmu(slide.widthPt),
    heightEmu: ptToEmu(slide.heightPt),
    slideBody: graphicFrame,
    slideRels: [{ id: "rIdChart", type: REL_TYPE.chart, target: "../charts/chart1.xml" }],
    notes: spec.notes,
    parts: {
      "ppt/charts/chart1.xml": chartXml(spec),
      "ppt/charts/_rels/chart1.xml.rels": relsXml([
        { id: "rIdData", type: REL_TYPE.package, target: "../embeddings/data1.xlsx" },
      ]),
      "ppt/embeddings/data1.xlsx": chartWorkbook(spec),
    },
    overrides: [{ part: "/ppt/charts/chart1.xml", type: CONTENT_TYPES.chart }],
    defaults: [{ ext: "xlsx", type: CONTENT_TYPES.xlsx }],
  });
}
