// The parts of a Word file the docx library can't write: charts, shapes and equations.
// The document is first written with a marker where each one goes, then the markers are
// swapped for the real XML and any extra files (charts and their data) are added.
import JSZip from "jszip";
import { CHART_COLORS, isLine, type ChartData, type ShapeData } from "../doc/graphics";
import { escapeXml as esc, toHex } from "./style-utils";

const EMU = 9525;
const NS = {
  wp: "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
  a: "http://schemas.openxmlformats.org/drawingml/2006/main",
  c: "http://schemas.openxmlformats.org/drawingml/2006/chart",
  r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
  wps: "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
  mc: "http://schemas.openxmlformats.org/markup-compatibility/2006",
  m: "http://schemas.openxmlformats.org/officeDocument/2006/math",
};
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const MARK = /<w:r>(?:<w:rPr>(?:(?!<\/w:rPr>).)*<\/w:rPr>)?<w:t[^>]*>\uE010asd(\d+)\uE011<\/w:t><\/w:r>/g;

/** Marks files written by this app, so opening one again doesn't warn about styling it never had. */
export const OWN = "ASD";

interface Placed {
  width: number;
  height: number;
  alt: string;
  wrap?: "left" | "right" | null;
}

export class WordParts {
  private raw: string[] = [];
  private charts: ChartData[] = [];

  /** The marker text for a piece of XML. */
  private mark(xml: string) {
    this.raw.push(xml);
    return `\uE010asd${this.raw.length - 1}\uE011`;
  }

  equation(omml: string, display: boolean): string {
    const m = `<m:oMath xmlns:m="${NS.m}">${omml}</m:oMath>`;
    return this.mark(display ? `<m:oMathPara xmlns:m="${NS.m}">${m}</m:oMathPara>` : m);
  }

  private drawing(kind: string, p: Placed, graphic: string): string {
    const id = 5000 + this.raw.length;
    const size = `<wp:extent cx="${Math.round(p.width * EMU)}" cy="${Math.round(p.height * EMU)}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>`;
    const rest = `<wp:docPr id="${id}" name="${OWN} ${kind} ${id}" descr="${esc(p.alt)}"/><wp:cNvGraphicFramePr/><a:graphic xmlns:a="${NS.a}">${graphic}</a:graphic>`;
    return `<w:drawing>${
      p.wrap
        ? `<wp:anchor xmlns:wp="${NS.wp}" distT="0" distB="0" distL="133350" distR="133350" simplePos="0" relativeHeight="${251658240 + id}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:align>${p.wrap}</wp:align></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>${size}<wp:wrapSquare wrapText="bothSides"/>${rest}</wp:anchor>`
        : `<wp:inline xmlns:wp="${NS.wp}" distT="0" distB="0" distL="0" distR="0">${size}${rest}</wp:inline>`
    }</w:drawing>`;
  }

  chart(data: ChartData, p: Placed): string {
    const n = this.charts.push(data);
    return this.mark(`<w:r>${this.drawing("Chart", p, `<a:graphicData uri="${NS.c}"><c:chart xmlns:c="${NS.c}" xmlns:r="${NS.r}" r:id="rIdAsdChart${n}"/></a:graphicData>`)}</w:r>`);
  }

  shape(s: ShapeData, p: Placed): string {
    const line = isLine(s.kind);
    // A speech bubble's tail hangs below the box Word measures; a level line has no height.
    const height = s.kind === "wedgeRoundRectCallout" ? p.height / 1.125 : line && p.height <= 24 ? 0 : p.height;
    const fill = (c: string | null) => (c ? `<a:solidFill><a:srgbClr val="${toHex(c)}"/></a:solidFill>` : "<a:noFill/>");
    const run = `<w:rPr><w:color w:val="${toHex(s.textColor)}"/><w:sz w:val="${Math.round(s.textSize * 2)}"/></w:rPr>`;
    const text = s.text && !line
      ? `<wps:txbx><w:txbxContent>${s.text.split("\n").map((t) => `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:jc w:val="${s.textAlign}"/></w:pPr><w:r>${run}<w:t xml:space="preserve">${esc(t)}</w:t></w:r></w:p>`).join("")}</w:txbxContent></wps:txbx>`
      : "";
    const wsp = `<a:graphicData uri="${NS.wps}"><wps:wsp xmlns:wps="${NS.wps}">${line ? "<wps:cNvCnPr/>" : "<wps:cNvSpPr/>"}<wps:spPr><a:xfrm${s.flip ? ' flipV="1"' : ""}><a:off x="0" y="0"/><a:ext cx="${Math.round(p.width * EMU)}" cy="${Math.round(height * EMU)}"/></a:xfrm><a:prstGeom prst="${line ? "line" : s.kind}"><a:avLst/></a:prstGeom>${line ? "" : fill(s.fill)}<a:ln w="${Math.round(s.lineWidth * 12700)}">${fill(s.line)}${s.kind === "arrow" ? '<a:tailEnd type="triangle"/>' : ""}</a:ln></wps:spPr>${text}<wps:bodyPr wrap="square" lIns="66675" tIns="47625" rIns="66675" bIns="47625" anchor="${s.textAlign === "left" ? "t" : "ctr"}"/></wps:wsp></a:graphicData>`;
    return this.mark(`<w:r><mc:AlternateContent xmlns:mc="${NS.mc}"><mc:Choice xmlns:wps="${NS.wps}" Requires="wps">${this.drawing("Shape", { ...p, height }, wsp)}</mc:Choice></mc:AlternateContent></w:r>`);
  }

  async finish(docxBase64: string): Promise<string> {
    if (!this.raw.length) return docxBase64;
    const zip = await JSZip.loadAsync(docxBase64, { base64: true });
    const edit = async (path: string, fn: (s: string) => string) => zip.file(path, fn(await zip.file(path)!.async("string")));
    await edit("word/document.xml", (s) => s.replace(MARK, (_m, i: string) => this.raw[+i] ?? ""));
    if (this.charts.length) {
      await edit("word/_rels/document.xml.rels", (s) => s.replace("</Relationships>", `${this.charts.map((_c, i) => `<Relationship Id="rIdAsdChart${i + 1}" Type="${REL}/chart" Target="charts/chart${i + 1}.xml"/>`).join("")}</Relationships>`));
      await edit("[Content_Types].xml", (s) =>
        s.replace("</Types>", `${/Extension="xlsx"/i.test(s) ? "" : '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>'}${this.charts.map((_c, i) => `<Override PartName="/word/charts/chart${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`).join("")}</Types>`));
      for (const [i, c] of this.charts.entries()) {
        zip.file(`word/charts/chart${i + 1}.xml`, chartXml(c));
        zip.file(`word/charts/_rels/chart${i + 1}.xml.rels`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/package" Target="../embeddings/Microsoft_Excel_Sheet${i + 1}.xlsx"/></Relationships>`);
        zip.file(`word/embeddings/Microsoft_Excel_Sheet${i + 1}.xlsx`, await chartWorkbook(c));
      }
    }
    return zip.generateAsync({ type: "base64", compression: "DEFLATE" });
  }
}

/** Column letters for a sheet: 0 is A. */
const col = (i: number): string => (i >= 26 ? col(Math.floor(i / 26) - 1) : "") + String.fromCharCode(65 + (i % 26));

function chartXml(c: ChartData): string {
  const n = c.labels.length;
  const round = c.kind === "pie" || c.kind === "doughnut";
  const solid = (hex: string) => `<a:solidFill><a:srgbClr val="${toHex(hex)}"/></a:solidFill>`;
  const color = (i: number) => c.series[i]?.color ?? CHART_COLORS[i % CHART_COLORS.length];
  const cat = `<c:cat><c:strRef><c:f>Sheet1!$A$2:$A$${n + 1}</c:f><c:strCache><c:ptCount val="${n}"/>${c.labels.map((l, i) => `<c:pt idx="${i}"><c:v>${esc(l)}</c:v></c:pt>`).join("")}</c:strCache></c:strRef></c:cat>`;
  const ser = c.series.map((s, i) => {
    const L = col(i + 1);
    const look = round
      ? c.labels.map((_l, k) => `<c:dPt><c:idx val="${k}"/><c:bubble3D val="0"/><c:spPr>${solid(CHART_COLORS[k % CHART_COLORS.length])}</c:spPr></c:dPt>`).join("")
      : "";
    const spPr = round ? "" : c.kind === "line" ? `<c:spPr><a:ln w="28575" cap="rnd">${solid(color(i))}<a:round/></a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size val="6"/><c:spPr>${solid(color(i))}</c:spPr></c:marker>` : `<c:spPr>${solid(color(i))}</c:spPr>${c.kind === "column" || c.kind === "bar" ? '<c:invertIfNegative val="0"/>' : ""}`;
    const labels = round ? `<c:dLbls><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr><c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr b="1">${solid("#ffffff")}</a:defRPr></a:pPr><a:endParaRPr lang="en-GB"/></a:p></c:txPr><c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="1"/><c:showBubbleSize val="0"/></c:dLbls>` : "";
    return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:strRef><c:f>Sheet1!$${L}$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>${esc(s.name)}</c:v></c:pt></c:strCache></c:strRef></c:tx>${spPr}${look}${labels}${cat}<c:val><c:numRef><c:f>Sheet1!$${L}$2:$${L}$${n + 1}</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="${n}"/>${s.values.map((v, k) => `<c:pt idx="${k}"><c:v>${v}</c:v></c:pt>`).join("")}</c:numCache></c:numRef></c:val>${c.kind === "line" ? '<c:smooth val="0"/>' : ""}</c:ser>`;
  }).join("");
  const axes = '<c:axId val="111111111"/><c:axId val="222222222"/>';
  const group = c.stacked ? "stacked" : c.kind === "column" || c.kind === "bar" ? "clustered" : "standard";
  const plot =
    c.kind === "pie" ? `<c:pieChart><c:varyColors val="1"/>${ser}<c:firstSliceAng val="0"/></c:pieChart>`
    : c.kind === "doughnut" ? `<c:doughnutChart><c:varyColors val="1"/>${ser}<c:firstSliceAng val="0"/><c:holeSize val="55"/></c:doughnutChart>`
    : c.kind === "line" ? `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${ser}<c:marker val="1"/>${axes}</c:lineChart>`
    : c.kind === "area" ? `<c:areaChart><c:grouping val="${group}"/><c:varyColors val="0"/>${ser}${axes}</c:areaChart>`
    : `<c:barChart><c:barDir val="${c.kind === "bar" ? "bar" : "col"}"/><c:grouping val="${group}"/><c:varyColors val="0"/>${ser}<c:gapWidth val="45"/>${c.stacked ? '<c:overlap val="100"/>' : ""}${axes}</c:barChart>`;
  const flat = c.kind === "bar";
  const axis = round ? "" :
    `<c:catAx><c:axId val="111111111"/><c:scaling><c:orientation val="${flat ? "maxMin" : "minMax"}"/></c:scaling><c:delete val="0"/><c:axPos val="${flat ? "l" : "b"}"/><c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="low"/><c:crossAx val="222222222"/><c:crosses val="autoZero"/></c:catAx>` +
    `<c:valAx><c:axId val="222222222"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${flat ? "b" : "l"}"/><c:majorGridlines><c:spPr><a:ln w="9525">${solid("#e0e0e0")}</a:ln></c:spPr></c:majorGridlines><c:numFmt formatCode="#,##0.######" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="111111111"/><c:crosses val="${flat ? "max" : "autoZero"}"/></c:valAx>`;
  const title = c.title ? `<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:pPr><a:defRPr sz="1300" b="1"/></a:pPr><a:r><a:rPr lang="en-GB" sz="1300" b="1"/><a:t>${esc(c.title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>` : '<c:autoTitleDeleted val="1"/>';
  const legend = round || c.series.length > 1 ? '<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>' : "";
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:chartSpace xmlns:c="${NS.c}" xmlns:a="${NS.a}" xmlns:r="${NS.r}"><c:roundedCorners val="0"/><c:chart>${title}<c:plotArea><c:layout/>${plot}${axis}</c:plotArea>${legend}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart><c:spPr>${solid("#ffffff")}<a:ln><a:noFill/></a:ln></c:spPr><c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData></c:chartSpace>`;
}

/** The small Excel workbook behind a chart, so its data can be edited in Word. */
async function chartWorkbook(c: ChartData): Promise<Uint8Array> {
  const x = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  const text = (ref: string, v: string) => `<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${esc(v)}</t></is></c>`;
  const rows = [
    `<row r="1">${text("A1", "")}${c.series.map((s, i) => text(`${col(i + 1)}1`, s.name)).join("")}</row>`,
    ...c.labels.map((l, r) => `<row r="${r + 2}">${text(`A${r + 2}`, l)}${c.series.map((s, i) => `<c r="${col(i + 1)}${r + 2}"><v>${s.values[r]}</v></c>`).join("")}</row>`),
  ];
  const head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  const rels = "http://schemas.openxmlformats.org/package/2006/relationships";
  const zip = new JSZip();
  zip.file("[Content_Types].xml", `${head}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`);
  zip.file("_rels/.rels", `${head}<Relationships xmlns="${rels}"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
  zip.file("xl/workbook.xml", `${head}<workbook xmlns="${x}" xmlns:r="${NS.r}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`);
  zip.file("xl/_rels/workbook.xml.rels", `${head}<Relationships xmlns="${rels}"><Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`);
  zip.file("xl/worksheets/sheet1.xml", `${head}<worksheet xmlns="${x}"><sheetData>${rows.join("")}</sheetData></worksheet>`);
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}
