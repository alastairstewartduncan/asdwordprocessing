import { describe, expect, it } from "vitest";
import mammoth from "mammoth";
import JSZip from "jszip";
import type { JSONContent } from "@tiptap/core";
import { exportDocx } from "../src/renderer/io/docx-export";
import { exportOdt, exportRtf } from "../src/renderer/io/exporters";
import { defaultDocSettings } from "../src/renderer/doc/model";
import { fillMergeFields, parseCsv, readability, rowsToMergeData } from "../src/renderer/features/text-tools";

const PNG_1PX =
  "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";

const doc: JSONContent = {
  type: "doc",
  content: [
    { type: "heading", attrs: { level: 1, textAlign: "center" }, content: [{ type: "text", text: "Annual Letter" }] },
    {
      type: "paragraph",
      content: [
        { type: "text", text: "Hello " },
        { type: "text", text: "bold", marks: [{ type: "bold" }] },
        { type: "text", text: " and " },
        { type: "text", text: "red Arial", marks: [{ type: "textStyle", attrs: { color: "#ff0000", fontFamily: "Arial", fontSize: "14pt" } }] },
        { type: "text", text: " link", marks: [{ type: "link", attrs: { href: "https://example.com" } }] },
        { type: "text", text: " £5 ✓" },
      ],
    },
    {
      type: "bulletList",
      content: [
        { type: "listItem", content: [{ type: "paragraph", content: [{ type: "text", text: "One" }] }] },
        { type: "listItem", content: [{ type: "paragraph", content: [{ type: "text", text: "Two" }] }] },
      ],
    },
    {
      type: "table",
      content: [
        { type: "tableRow", content: [
          { type: "tableHeader", attrs: { colspan: 1, rowspan: 1 }, content: [{ type: "paragraph", content: [{ type: "text", text: "Item" }] }] },
          { type: "tableHeader", attrs: { colspan: 1, rowspan: 1 }, content: [{ type: "paragraph", content: [{ type: "text", text: "Price" }] }] },
        ] },
        { type: "tableRow", content: [
          { type: "tableCell", attrs: { colspan: 1, rowspan: 1 }, content: [{ type: "paragraph", content: [{ type: "text", text: "Pen" }] }] },
          { type: "tableCell", attrs: { colspan: 1, rowspan: 1 }, content: [{ type: "paragraph", content: [{ type: "text", text: "£1" }] }] },
        ] },
      ],
    },
    { type: "pageBreak" },
    {
      type: "paragraph",
      content: [
        { type: "text", text: "Kept ", marks: [{ type: "comment", attrs: { id: "c1", author: "Ali", text: "Nice", date: "2026-01-01T00:00:00Z" } }] },
        { type: "text", text: "added", marks: [{ type: "insertion", attrs: { author: "Ali", date: "2026-01-01T00:00:00Z" } }] },
        { type: "text", text: "removed", marks: [{ type: "deletion", attrs: { author: "Ali", date: "2026-01-01T00:00:00Z" } }] },
      ],
    },
    { type: "image", attrs: { src: PNG_1PX, alt: "dot", width: 50 } },
  ],
};

const settings = { ...defaultDocSettings({ size: "A4", orientation: "portrait", margins: { top: 20, right: 20, bottom: 20, left: 20 } }, "modern"), header: "Acme Ltd", footer: "Page {PAGE} of {PAGES}" };
const sizer = () => ({ width: 1, height: 1 });

describe("docx export", () => {
  it("produces a Word file that round-trips text, structure and review marks", async () => {
    const b64 = await exportDocx(doc, settings, sizer);
    const buf = Buffer.from(b64, "base64");
    const { value: html } = await mammoth.convertToHtml({ buffer: buf });
    expect(html).toContain("<h1>Annual Letter</h1>");
    expect(html).toContain("<strong>bold</strong>");
    expect(html).toMatch(/<ul><li>One<\/li><li>Two<\/li><\/ul>/);
    expect(html).toContain("<table>");
    expect(html).toContain("Pen");
    expect(html).toContain('href="https://example.com"');
    expect(html).toContain("£5 ✓");
    expect(html).toContain("<img");

    const zip = await JSZip.loadAsync(buf);
    const xml = await zip.file("word/document.xml")!.async("string");
    expect(xml).toContain("<w:ins ");
    expect(xml).toContain("<w:del ");
    expect(xml).toContain("<w:delText");
    expect(xml).toContain('w:br w:type="page"');
    expect(xml).toContain("<w:commentRangeStart");
    expect(xml).toMatch(/w:orient="portrait"|<w:pgSz/);
    const comments = await zip.file("word/comments.xml")!.async("string");
    expect(comments).toContain("Nice");
    expect(comments).toContain('w:author="Ali"');
    const files = Object.keys(zip.files);
    expect(files.some((f) => /word\/header\d*\.xml/.test(f))).toBe(true);
    const footer = await zip.file(files.find((f) => /word\/footer\d*\.xml/.test(f))!)!.async("string");
    expect(footer).toContain("PAGE");
    expect(footer).toContain("NUMPAGES");
  });
});

describe("odt export", () => {
  it("writes a valid OpenDocument package", async () => {
    const b64 = await exportOdt(doc, settings, sizer);
    const zip = await JSZip.loadAsync(Buffer.from(b64, "base64"));
    expect(Object.keys(zip.files)[0]).toBe("mimetype");
    expect(await zip.file("mimetype")!.async("string")).toBe("application/vnd.oasis.opendocument.text");
    const content = await zip.file("content.xml")!.async("string");
    expect(content).toContain("Annual Letter");
    expect(content).toContain("<table:table ");
    expect(content).not.toContain("removed");
    const styles = await zip.file("styles.xml")!.async("string");
    expect(styles).toContain("<text:page-number");
    expect(Object.keys(zip.files).some((f) => f.startsWith("Pictures/"))).toBe(true);
  });
});

describe("rtf export", () => {
  it("writes RTF with fonts, colours and escaped unicode", () => {
    const rtf = exportRtf(doc, settings);
    expect(rtf.startsWith("{\\rtf1")).toBe(true);
    expect(rtf).toContain("Arial");
    expect(rtf).toContain("\\red255\\green0\\blue0");
    expect(rtf).toContain("\\u163?"); // £
    expect(rtf).toContain("\\page");
    expect(rtf).toContain("HYPERLINK");
    expect(rtf).not.toContain("removed");
    // Balanced braces.
    let depth = 0;
    for (let i = 0; i < rtf.length; i++) {
      if (rtf[i] === "\\") { i++; continue; }
      if (rtf[i] === "{") depth++;
      if (rtf[i] === "}") depth--;
      expect(depth).toBeGreaterThanOrEqual(0);
    }
    expect(depth).toBe(0);
  });
});

describe("text tools", () => {
  it("scores readability", () => {
    const r = readability("The cat sat on the mat. It was happy.");
    expect(r.words).toBe(9);
    expect(r.sentences).toBe(2);
    expect(r.readingEase).toBeGreaterThan(80);
  });

  it("parses CSV with quotes and builds merge data", () => {
    const rows = parseCsv('FirstName,Town\n"Smith, Jo","St ""Ives"""\nAmy,Leeds\n');
    expect(rows).toEqual([["FirstName", "Town"], ["Smith, Jo", 'St "Ives"'], ["Amy", "Leeds"]]);
    const data = rowsToMergeData(rows);
    expect(data.fields).toEqual(["FirstName", "Town"]);
    expect(fillMergeFields("Dear {{ firstname }} of {{Town}} {{Missing}}", data.records[1])).toBe("Dear Amy of Leeds {{Missing}}");
  });
});
