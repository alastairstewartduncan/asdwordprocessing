import { beforeAll, describe, expect, it } from "vitest";
import JSZip from "jszip";
import { DOMParser as XmlParser } from "@xmldom/xmldom";
import type { JSONContent } from "@tiptap/core";
import { readDocx } from "../src/renderer/io/import-docx";
import { exportDocx } from "../src/renderer/io/docx-export";
import { defaultDocSettings } from "../src/renderer/doc/model";

beforeAll(() => {
  (globalThis as Record<string, unknown>).DOMParser = XmlParser;
});

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"';
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

const STYLES = `<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:asciiTheme="minorHAnsi"/><w:sz w:val="22"/></w:rPr></w:rPrDefault>
<w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:before="360" w:after="80"/></w:pPr><w:rPr><w:rFonts w:asciiTheme="majorHAnsi"/><w:color w:val="0F4761"/><w:sz w:val="40"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Letter"><w:name w:val="My Letter"/><w:basedOn w:val="Normal"/><w:pPr><w:jc w:val="both"/></w:pPr><w:rPr><w:i/><w:color w:val="444444"/></w:rPr></w:style>
<w:style w:type="character" w:styleId="Shout"><w:name w:val="Shout"/><w:rPr><w:b/></w:rPr></w:style>
<w:style w:type="table" w:styleId="Fancy"><w:name w:val="Fancy"/><w:tblPr><w:tblBorders><w:top w:val="single"/></w:tblBorders></w:tblPr><w:tblStylePr w:type="firstRow"><w:rPr><w:color w:val="FFFFFF"/></w:rPr><w:tcPr><w:shd w:val="clear" w:fill="156082"/></w:tcPr></w:tblStylePr></w:style>`;

const NUMBERING = `<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl><w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="lowerRoman"/><w:lvlText w:val="%2."/></w:lvl></w:abstractNum>
<w:abstractNum w:abstractNumId="2"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/></w:lvl></w:abstractNum>
<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="2"/></w:num>`;

async function word(body: string, extra: Record<string, string> = {}, rels = "", sect = "") {
  const zip = new JSZip();
  zip.file("word/document.xml", `<?xml version="1.0"?><w:document ${W}><w:body>${body}<w:sectPr>${sect}<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>`);
  zip.file("word/styles.xml", `<w:styles ${W}>${STYLES}</w:styles>`);
  zip.file("word/numbering.xml", `<w:numbering ${W}>${NUMBERING}</w:numbering>`);
  zip.file("word/theme/theme1.xml", `<a:theme xmlns:a="a"><a:majorFont><a:latin typeface="Aptos Display"/></a:majorFont><a:minorFont><a:latin typeface="Aptos"/></a:minorFont></a:theme>`);
  zip.file("word/_rels/document.xml.rels", `<Relationships>${rels}</Relationships>`);
  for (const [k, v] of Object.entries(extra)) zip.file(k, v);
  return readDocx(await zip.generateAsync({ type: "uint8array" }));
}
const r = (t: string, pr = "") => `<w:r>${pr ? `<w:rPr>${pr}</w:rPr>` : ""}<w:t xml:space="preserve">${t}</w:t></w:r>`;
const p = (inner: string, pr = "") => `<w:p>${pr ? `<w:pPr>${pr}</w:pPr>` : ""}${inner}</w:p>`;
const li = (t: string, numId: number, ilvl = 0) => p(r(t), `<w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="${numId}"/></w:numPr>`);

describe("Word import", () => {
  it("takes the document's fonts and styles, and leaves plain text unmarked", async () => {
    const d = await word(p(r("Hello")) + p(r("Big news"), '<w:pStyle w:val="Heading1"/>'));
    expect(d.html).toBe("<p>Hello</p><h1>Big news</h1>");
    expect(d.theme).toMatchObject({ bodyFont: "Aptos", bodySize: 11, lineHeight: 1.08, spaceAfter: 8, headingFont: "Aptos Display" });
    expect(d.theme!.styles!.h1).toMatchObject({ size: 20, color: "#0f4761", bold: false, before: 18, after: 4 });
    expect(d.lost).toEqual([]);
  });

  it("keeps character formatting from styles and from the text itself", async () => {
    const d = await word(p(r("a", '<w:rFonts w:ascii="Arial"/><w:sz w:val="28"/><w:color w:val="FF0000"/>') + r("b", '<w:rStyle w:val="Shout"/><w:highlight w:val="yellow"/>') + r("c", '<w:b w:val="0"/>') + r("d", "<w:smallCaps/>")));
    expect(d.html).toContain('<span style="font-family: Arial; font-size: 14pt; color: #ff0000">a</span>');
    expect(d.html).toContain('<mark data-color="#ffff00" style="background-color: #ffff00"><strong>b</strong></mark>c');
    expect(d.html).toContain('<span data-caps="small">d</span>');
  });

  it("keeps alignment, indents and spacing", async () => {
    const d = await word(p(r("x"), '<w:pStyle w:val="Letter"/><w:ind w:left="720" w:hanging="360"/><w:spacing w:before="240" w:after="0" w:line="480"/>'));
    expect(d.html).toContain('style="text-align: justify; margin-left: 36pt; text-indent: -18pt; margin-top: 12pt; margin-bottom: 0pt; line-height: calc(2 * var(--lf, 1.2))"');
    expect(d.html).toContain('<em><span style="color: #444444">x</span></em>');
  });

  it("nests lists and carries numbering on after a break", async () => {
    const d = await word(li("one", 1) + li("sub", 1, 1) + li("two", 1) + p(r("between")) + li("three", 1) + li("dot", 2));
    expect(d.html.replace(/ style="[^"]*"/g, "")).toBe(
      '<ol type="1"><li><p>one</p><ol type="i"><li><p>sub</p></li></ol></li><li><p>two</p></li></ol><p>between</p><ol type="1" start="3"><li><p>three</p></li></ol><ul><li><p>dot</p></li></ul>',
    );
  });

  it("reads comments with replies, tracked changes, footnotes and merge fields", async () => {
    const d = await word(
      p('<w:commentRangeStart w:id="0"/>' + r("noted") + '<w:commentRangeEnd w:id="0"/>' +
        `<w:ins w:author="Jo" w:date="2026-01-02T00:00:00Z">${r("new")}</w:ins><w:del w:author="Jo" w:date="2026-01-02T00:00:00Z"><w:r><w:delText>old</w:delText></w:r></w:del>` +
        '<w:r><w:footnoteReference w:id="2"/></w:r>' +
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> MERGEFIELD FirstName \\* MERGEFORMAT </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>' + r("«FirstName»") + '<w:r><w:fldChar w:fldCharType="end"/></w:r>' + r("!")),
      {
        "word/comments.xml": `<w:comments ${W}><w:comment w:id="0" w:author="Ali" w:date="2026-01-01T00:00:00Z"><w:p w14:paraId="A1">${r("Check this")}</w:p></w:comment><w:comment w:id="1" w:author="Bo"><w:p w14:paraId="A2">${r("Done")}</w:p></w:comment></w:comments>`,
        "word/commentsExtended.xml": `<w15:commentsEx ${W}><w15:commentEx w15:paraId="A1"/><w15:commentEx w15:paraId="A2" w15:paraIdParent="A1"/></w15:commentsEx>`,
        "word/footnotes.xml": `<w:footnotes ${W}><w:footnote w:type="separator" w:id="-1"/><w:footnote w:id="2">${p(r(" A source"))}</w:footnote></w:footnotes>`,
      },
    );
    expect(d.html).toContain('data-author="Ali" data-date="2026-01-01T00:00:00Z" data-text="Check this&#10;Bo: Done">noted</span>');
    expect(d.html).toContain('<ins data-author="Jo" data-date="2026-01-02T00:00:00Z">new</ins>');
    expect(d.html).toContain('<del data-author="Jo" data-date="2026-01-02T00:00:00Z">old</del>');
    expect(d.html).toContain('<sup data-footnote="A source"></sup>{{FirstName}}!');
  });

  it("reads tables: widths, merged cells, shading, style rows and missing borders", async () => {
    const tc = (t: string, pr = "") => `<w:tc><w:tcPr>${pr}</w:tcPr>${p(r(t))}</w:tc>`;
    const grid = '<w:tblGrid><w:gridCol w:w="1500"/><w:gridCol w:w="3000"/></w:tblGrid>';
    const d = await word(
      `<w:tbl><w:tblPr><w:tblStyle w:val="Fancy"/><w:tblLook w:val="0420" w:firstRow="1" w:noHBand="1"/></w:tblPr>${grid}<w:tr>${tc("wide", '<w:gridSpan w:val="2"/>')}</w:tr><w:tr>${tc("tall", '<w:vMerge w:val="restart"/>')}${tc("b", '<w:shd w:val="clear" w:fill="FFF2CC"/>')}</w:tr><w:tr>${tc("", "<w:vMerge/>")}${tc("c")}</w:tr></w:tbl>` +
      `<w:tbl><w:tblPr/>${grid}<w:tr>${tc("x")}${tc("y")}</w:tr></w:tbl>`,
    );
    expect(d.html).toContain('<td colspan="2" colwidth="100,200" style="background-color: #156082">');
    expect(d.html).toContain('<span style="color: #ffffff">wide</span>');
    expect(d.html).toContain('<td rowspan="2" colwidth="100">');
    expect(d.html).toContain('<td colwidth="200" style="background-color: #fff2cc">');
    expect(d.html).toContain('<table data-no-borders="">');
  });

  it("reads headers and footers with page numbers and a different first page", async () => {
    const f = (c: string) => `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>${c}</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${r("9")}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
    const d = await word(p(r("x")),
      { "word/footer1.xml": `<w:ftr ${W}>${p(r("Page ") + f("PAGE") + r(" of ") + f("NUMPAGES"))}</w:ftr>`, "word/header2.xml": `<w:hdr ${W}>${p(r("Letterhead"))}</w:hdr>` },
      `<Relationship Id="f1" Type="${R}/footer" Target="footer1.xml"/><Relationship Id="h2" Type="${R}/header" Target="header2.xml"/>`,
      '<w:headerReference w:type="first" r:id="h2"/><w:footerReference w:type="default" r:id="f1"/><w:titlePg/>');
    expect(d.footer).toBe("Page {PAGE} of {PAGES}");
    expect(d).toMatchObject({ differentFirst: true, firstHeader: "Letterhead", firstFooter: "" });
    expect(d.page).toMatchObject({ size: "A4", orientation: "portrait", margins: { top: 25.4, left: 25.4 } });
  });

  it("says what it can't keep", async () => {
    const d = await word(p('<w:r><w:drawing><wp:anchor xmlns:wp="wp"><c:chart xmlns:c="c"/></wp:anchor></w:drawing></w:r>'));
    expect(d.lost!.join()).toContain("charts");
  });
});

const D = 'xmlns:wp="wp" xmlns:a="a" xmlns:c="c" xmlns:pic="pic" xmlns:wps="wps" xmlns:mc="mc" xmlns:m="m"';
const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";
const anchor = (h: string, wrap: string, graphic: string, v = 'relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset>') =>
  `<w:drawing ${D}><wp:anchor><wp:positionH relativeFrom="column">${h}</wp:positionH><wp:positionV ${v}</wp:positionV><wp:extent cx="1905000" cy="952500"/>${wrap}<wp:docPr id="1" name="x" descr="A dot"/>${graphic}</wp:anchor></w:drawing>`;
const blip = (id: string) => `<a:graphic><pic:pic><a:blip r:embed="${id}"/></pic:pic></a:graphic>`;

describe("Word pictures, charts, shapes and equations", () => {
  const media = { "word/media/image1.png": Buffer.from(PNG, "base64") as unknown as string };
  const rel = (id: string, target: string) => `<Relationship Id="${id}" Type="t" Target="${target}"/>`;

  it("keeps text wrapping round a picture without splitting the paragraph", async () => {
    const d = await word(p(r("Before ") + `<w:r>${anchor("<wp:align>right</wp:align>", "<wp:wrapSquare/>", blip("p1"))}</w:r>` + r("after")), media, rel("p1", "media/image1.png"));
    expect(d.html).toMatch(/^<img src="data:image\/png[^>]* alt="A dot" width="200" height="100" data-wrap="right"><p>Before after<\/p>$/);
    expect(d.lost).toEqual([]);
    const far = await word(p(`<w:r>${anchor("<wp:posOffset>3900000</wp:posOffset>", "<wp:wrapTight/>", blip("p1"))}</w:r>` + r("x")), media, rel("p1", "media/image1.png"));
    expect(far.html).toContain('data-wrap="right"');
    expect(far.lost!.join()).toContain("exact position");
  });

  it("reads a chart's data, type and colours", async () => {
    const pts = (...v: (string | number)[]) => `<c:ptCount val="${v.length}"/>${v.map((x, i) => `<c:pt idx="${i}"><c:v>${x}</c:v></c:pt>`).join("")}`;
    const ser = (name: string, fill: string, ...v: number[]) => `<c:ser><c:tx><c:strRef><c:strCache>${pts(name)}</c:strCache></c:strRef></c:tx><c:spPr><a:solidFill>${fill}</a:solidFill></c:spPr><c:cat><c:strRef><c:strCache>${pts("North", "South")}</c:strCache></c:strRef></c:cat><c:val><c:numRef><c:numCache>${pts(...v)}</c:numCache></c:numRef></c:val></c:ser>`;
    const chart = `<c:chartSpace ${D}><c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>Sales &amp; costs</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:barChart><c:barDir val="bar"/><c:grouping val="stacked"/>${ser("A", '<a:srgbClr val="FF0000"/>', 1, 2.5)}${ser("B", '<a:schemeClr val="accent1"><a:lumMod val="50000"/></a:schemeClr>', -3, 4)}</c:barChart></c:plotArea></c:chart></c:chartSpace>`;
    const theme = { "word/theme/theme1.xml": '<a:theme xmlns:a="a"><a:clrScheme><a:accent1><a:srgbClr val="4472C4"/></a:accent1></a:clrScheme></a:theme>' };
    const d = await word(p(`<w:r><w:drawing ${D}><wp:inline><wp:extent cx="4572000" cy="2743200"/><wp:docPr id="1" name="Chart 1"/><a:graphic><a:graphicData><c:chart r:id="c1"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`), { "word/charts/chart1.xml": chart, ...theme }, rel("c1", "charts/chart1.xml"));
    const json = /data-chart="([^"]*)"/.exec(d.html)![1].replace(/&quot;/g, '"').replace(/&amp;/g, "&");
    expect(JSON.parse(json)).toEqual({ kind: "bar", title: "Sales & costs", labels: ["North", "South"], stacked: true, series: [{ name: "A", values: [1, 2.5], color: "#ff0000" }, { name: "B", values: [-3, 4], color: "#223962" }] });
    expect(d.html).toContain('width="480" height="288"');
    expect(d.lost!.join()).toContain("chart styling");
  });

  it("reads shapes with their text, and says when it can't", async () => {
    const shape = (prst: string) => `<w:r><mc:AlternateContent ${D}><mc:Choice Requires="wps">${anchor("<wp:align>left</wp:align>", "<wp:wrapSquare/>", `<a:graphic><a:graphicData><wps:wsp><wps:spPr><a:prstGeom prst="${prst}"/><a:solidFill><a:srgbClr val="FFEE00"/></a:solidFill><a:ln w="25400"><a:noFill/></a:ln></wps:spPr><wps:txbx><w:txbxContent><w:p><w:pPr><w:jc w:val="center"/></w:pPr>${r("Hello", '<w:sz w:val="32"/>')}</w:p><w:p>${r("there", '<w:sz w:val="32"/>')}</w:p></w:txbxContent></wps:txbx></wps:wsp></a:graphicData></a:graphic>`)}</mc:Choice><mc:Fallback><w:pict/></mc:Fallback></mc:AlternateContent></w:r>`;
    const d = await word(p(shape("ellipse") + r("text")));
    const data = JSON.parse(/data-shape="([^"]*)"/.exec(d.html)![1].replace(/&quot;/g, '"'));
    expect(data).toMatchObject({ kind: "ellipse", fill: "#ffee00", line: null, lineWidth: 2, text: "Hello\nthere", textSize: 16, textAlign: "center" });
    expect(d.lost).toEqual([]);
    expect((await word(p(shape("cloud")))).lost!.join()).toContain("text boxes");
  });

  it("reads equations", async () => {
    const M = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"';
    const mr = (t: string) => `<m:r><m:t>${t}</m:t></m:r>`;
    const d = await word(p(r("If ") + `<m:oMath ${M}><m:f><m:num>${mr("𝑎+1")}</m:num><m:den>${mr("π")}</m:den></m:f></m:oMath>`) + p(`<m:oMathPara ${M}><m:oMath><m:sSup><m:e>${mr("x")}</m:e><m:sup>${mr("2")}</m:sup></m:sSup></m:oMath></m:oMathPara>`));
    expect(d.html).toBe('<p>If <span data-equation="\\frac{a+1}{\\pi }"></span></p><p style="text-align: center"><span data-equation="x^{2}" data-display=""></span></p>');
    expect(d.lost).toEqual([]);
  });

  it("reads a logo in the header and makes room for it", async () => {
    const logo = `<w:drawing ${D}><wp:inline><wp:extent cx="1905000" cy="1905000"/><a:graphic><pic:pic><a:blip r:embed="h1"/></pic:pic></a:graphic></wp:inline></w:drawing>`;
    const d = await word(p(r("x")), {
      ...media,
      "word/header1.xml": `<w:hdr ${W}>${p(`<w:r>${logo}</w:r>`, '<w:jc w:val="right"/>')}${p(r("Acme"))}</w:hdr>`,
      "word/_rels/header1.xml.rels": `<Relationships>${rel("h1", "media/image1.png")}</Relationships>`,
    }, rel("rh", "header1.xml"), '<w:headerReference w:type="default" r:id="rh"/>');
    expect(d.header).toBe("Acme");
    expect(d.extras).toMatchObject({ headerAlign: "left", headerPicture: { width: 200, height: 200, align: "right" } });
    expect(d.page!.margins!.top).toBeGreaterThan(65);
  });

  it("writes them all back so they reopen the same", async () => {
    const settings = { ...defaultDocSettings({ size: "A4", orientation: "portrait", margins: { top: 30, right: 20, bottom: 30, left: 20 } }, "classic"), header: "Acme", headerAlign: "left" as const, headerPicture: { src: `data:image/png;base64,${PNG}`, width: 60, height: 40, align: "right" as const } };
    const shape = { kind: "wedgeRoundRectCallout", fill: "#ffe08a", line: null, lineWidth: 1, text: "Hi & bye\nnow", textColor: "#112233", textSize: 12, textAlign: "center" };
    const chart = { kind: "pie", title: "T", labels: ["a", "b"], series: [{ name: "s", values: [1, 2] }, { name: "hidden", values: [3, 4] }] };
    const doc: JSONContent = { type: "doc", content: [
      { type: "shape", attrs: { data: shape, width: 200, height: 90, wrap: "right" } },
      { type: "paragraph", content: [{ type: "text", text: "Beside " }, { type: "equation", attrs: { latex: "\\sqrt{x}" } }] },
      { type: "chart", attrs: { data: chart, width: 300, height: 200, align: "center" } },
      { type: "image", attrs: { src: `data:image/png;base64,${PNG}`, width: 50, wrap: "left" } },
      { type: "paragraph", content: [{ type: "text", text: "End" }] },
    ] };
    const b64 = await exportDocx(doc, settings, () => ({ width: 1, height: 1 }));
    const zip = await JSZip.loadAsync(b64, { base64: true });
    for (const f of Object.keys(zip.files).filter((n) => /\.(xml|rels)$/.test(n))) {
      const errors: string[] = [];
      new XmlParser({ errorHandler: (_level: string, m: string) => { errors.push(m); } }).parseFromString(await zip.file(f)!.async("string"), "text/xml");
      expect(errors, f).toEqual([]);
    }
    expect(await zip.file("word/document.xml")!.async("string")).not.toMatch(/\uE010/);
    expect(await zip.file("[Content_Types].xml")!.async("string")).toContain("/word/charts/chart1.xml");
    const book = await JSZip.loadAsync(await zip.file("word/embeddings/Microsoft_Excel_Sheet1.xlsx")!.async("uint8array"));
    expect(await book.file("xl/worksheets/sheet1.xml")!.async("string")).toContain('<c r="C3"><v>4</v></c>');
    const d = await readDocx(Buffer.from(b64, "base64"));
    expect(d.lost).toEqual([]);
    const data = (n: string) => JSON.parse(new RegExp(`data-${n}="([^"]*)"`).exec(d.html)![1].replace(/&quot;/g, '"').replace(/&amp;/g, "&"));
    expect(data("shape")).toEqual(shape);
    expect(data("chart")).toEqual(chart);
    expect(d.html).toMatch(/width="200" height="90" data-wrap="right"><p>Beside <span data-equation="\\sqrt\{x\}"><\/span><\/p><img data-chart=[^>]*width="300" height="200" data-align="center"><img src=[^>]*data-wrap="left"><p>End<\/p>$/);
    expect(d.extras).toMatchObject({ headerAlign: "left", headerPicture: { width: 60, height: 40, align: "right" } });
  });
});

describe("saving and reopening a Word file", () => {
  it("keeps everything the app can make", async () => {
    const t = (text: string, ...marks: JSONContent[]) => ({ type: "text", text, ...(marks.length ? { marks } : {}) }) as JSONContent;
    const c = { type: "comment", attrs: { id: "c1", author: "Ali", text: "Spans two", date: "2026-01-01T00:00:00Z" } };
    const doc: JSONContent = {
      type: "doc",
      content: [
        { type: "paragraph", attrs: { styleName: "title" }, content: [t("My title")] },
        { type: "heading", attrs: { level: 2 }, content: [t("Part")] },
        { type: "paragraph", attrs: { textAlign: "center", indentLeft: 36, firstLine: -18, spaceBefore: 6, spaceAfter: 0, lineSpacing: "1.5" }, content: [t("one\ttab "), t("red", { type: "textStyle", attrs: { color: "#ff0000", fontFamily: "Arial", fontSize: "14pt" } }), t("two", c)] },
        { type: "paragraph", attrs: { pageBreakBefore: true }, content: [t("three", c), { type: "footnote", attrs: { text: "See page 9" } }] },
        { type: "paragraph", attrs: { shade: "#fff2cc", lineBelow: "#1f5aa6" }, content: [t("callout")] },
        { type: "orderedList", attrs: { start: 4, type: "A" }, content: [{ type: "listItem", content: [{ type: "paragraph", content: [t("item")] }] }] },
        { type: "table", attrs: { borders: false }, content: [{ type: "tableRow", content: [
          { type: "tableCell", attrs: { colspan: 1, rowspan: 1, colwidth: [120], background: "#dbe7f6" }, content: [{ type: "paragraph", content: [t("cell")] }] },
          { type: "tableCell", attrs: { colspan: 1, rowspan: 1, colwidth: [200] }, content: [{ type: "paragraph" }] },
        ] }] },
        { type: "tableOfContents", attrs: { items: [{ level: 2, text: "Part", page: 1 }] } },
      ],
    };
    const settings = { ...defaultDocSettings({ size: "A5", orientation: "landscape", margins: { top: 20, right: 15, bottom: 20, left: 15 } }, "modern"), columns: 2 as const, header: "Top", differentFirst: true, firstFooter: "First" };
    const b64 = await exportDocx(doc, settings, () => undefined);
    // Line spacing must say it's a multiple: some apps read a bare number as an exact height and clip pictures.
    const parts = await JSZip.loadAsync(b64, { base64: true });
    for (const f of ["word/document.xml", "word/styles.xml"])
      for (const tag of (await parts.file(f)!.async("string")).match(/<w:spacing [^>]*w:line="[^>]*>/g) ?? []) expect(tag).toContain('w:lineRule="auto"');
    const xml = await (await JSZip.loadAsync(b64, { base64: true })).file("word/document.xml")!.async("string");
    expect(xml.match(/<w:commentRangeStart/g)).toHaveLength(1);
    expect(xml.match(/<w:commentRangeEnd/g)).toHaveLength(1);
    expect(xml).toContain("<w:tab/>");
    const d = await readDocx(Buffer.from(b64, "base64"));
    expect(d.lost).toEqual([]);
    expect(d.html).toContain('<p data-style="title">My title</p><h2>Part</h2>');
    expect(d.html).toContain('style="text-align: center; margin-left: 36pt; text-indent: -18pt; margin-top: 6pt; margin-bottom: 0pt; line-height: calc(1.5 * var(--lf, 1.2))">one\ttab <span style="font-family: Arial; font-size: 14pt; color: #ff0000">red</span>');
    expect(d.html).toMatch(/data-text="Spans two">two<\/span><\/p><p data-break-before="">.*data-text="Spans two">three<\/span><sup data-footnote="See page 9"><\/sup><\/p>/);
    expect(d.html).toContain('<p data-shade="#fff2cc" data-line-below="#1f5aa6">callout</p>');
    expect(d.html).toContain('<ol type="A" start="4"><li><p>item</p></li></ol>');
    expect(d.html).toContain('<table data-no-borders=""><tbody><tr><td colwidth="120" style="background-color: #dbe7f6"><p>cell</p></td><td colwidth="200"><p></p></td></tr></tbody></table>');
    expect(d.html).toContain("data-toc");
    expect(d.html).not.toContain("Contents</");
    expect(d).toMatchObject({ header: "Top", differentFirst: true, firstHeader: "", firstFooter: "First", columns: 2, page: { size: "A5", orientation: "landscape" } });
    expect(d.theme).toMatchObject({ bodyFont: "Calibri", bodySize: 11, headingColor: "#1f4e79", lineHeight: 1.15, spaceAfter: 8 });
  });
});
