import { describe, expect, it } from "vitest";
import JSZip from "jszip";
import { importRtf } from "../src/renderer/io/import-rtf";
import { exportRtf } from "../src/renderer/io/exporters";
import { csvToTable } from "../src/renderer/io/importers";
import { docxToDotx } from "../src/renderer/io/export-extra";
import { exportDocx } from "../src/renderer/io/docx-export";
import { defaultDocSettings } from "../src/renderer/doc/model";
import { formatForName, SAVE_IN_PLACE } from "../src/shared/formats";

const settings = defaultDocSettings({ size: "A4", orientation: "portrait", margins: { top: 25, right: 25, bottom: 25, left: 25 } });

describe("RTF import", () => {
  it("reads text, formatting, colours and alignment", () => {
    const rtf = String.raw`{\rtf1\ansi\deff0{\fonttbl{\f0 Times New Roman;}{\f1 Arial;}}{\colortbl ;\red255\green0\blue0;}
{\info{\title Secret}}
\pard\qc\b Title\b0\par
\pard Hello {\i world} \cf1 red\cf0  caf\'e9 \u8364?5\par
{\*\generator Something;}Last line\par}`;
    const { html } = importRtf(rtf);
    expect(html).toContain('<p style="text-align:center"><strong>Title</strong></p>');
    expect(html).toContain("<em>world</em>");
    expect(html).toContain('<span style="color:#ff0000">red</span>');
    expect(html).toContain("café");
    expect(html).toContain("€5");
    expect(html).not.toContain("Secret");
    expect(html).not.toContain("Something");
    expect(html).toContain("Last line");
  });

  it("reads tables", () => {
    const rtf = String.raw`{\rtf1\ansi
\trowd\cellx1000\cellx2000\pard\intbl A\cell B\cell\row
\trowd\cellx1000\cellx2000\pard\intbl C\cell D\cell\row
\pard After\par}`;
    const { html } = importRtf(rtf);
    expect(html).toMatch(/<table><tbody><tr><td><p>A<\/p><\/td><td><p>B<\/p><\/td><\/tr><tr><td><p>C<\/p><\/td><td><p>D<\/p><\/td><\/tr><\/tbody><\/table><p>After<\/p>/);
  });

  it("round-trips the app's own RTF export", () => {
    const doc = { type: "doc", content: [
      { type: "heading", attrs: { level: 1 }, content: [{ type: "text", text: "Heading" }] },
      { type: "paragraph", content: [{ type: "text", text: "Bold", marks: [{ type: "bold" }] }, { type: "text", text: " plain £" }] },
    ] };
    const { html } = importRtf(exportRtf(doc, settings));
    expect(html).toContain("Heading");
    expect(html).toContain("<strong>Bold</strong>");
    expect(html).toContain("plain £");
  });

  it("refuses files that aren't RTF", () => {
    expect(() => importRtf("hello")).toThrow();
  });
});

describe("CSV import", () => {
  it("makes a table with a header row", () => {
    const html = csvToTable('Name,Town\n"Smith, J",London\nJones,Leeds\n');
    expect(html).toContain("<th><p>Name</p></th>");
    expect(html).toContain("<td><p>Smith, J</p></td>");
    expect(html.match(/<tr>/g)).toHaveLength(3);
  });
});

describe("Word template export", () => {
  it("marks the document as a template", async () => {
    const docx = await exportDocx({ type: "doc", content: [{ type: "paragraph", content: [{ type: "text", text: "Hi" }] }] }, settings, () => undefined);
    const dotx = await docxToDotx(docx);
    const zip = await JSZip.loadAsync(dotx, { base64: true });
    const types = await zip.file("[Content_Types].xml")!.async("string");
    expect(types).toContain("wordprocessingml.template.main+xml");
    expect(types).not.toContain("wordprocessingml.document.main+xml");
  });
});

describe("file types", () => {
  it("recognises the formats it opens", () => {
    expect(formatForName("Letter.DOCX")).toBe("docx");
    expect(formatForName("Letterhead.dotx")).toBe("docx");
    expect(formatForName("notes.odt")).toBe("odt");
    expect(formatForName("old.rtf")).toBe("rtf");
    expect(formatForName("list.csv")).toBe("csv");
    expect(formatForName("old.doc")).toBeUndefined();
    expect(SAVE_IN_PLACE.test("Letterhead.dotx")).toBe(false);
    expect(SAVE_IN_PLACE.test("notes.odt")).toBe(true);
  });
});
