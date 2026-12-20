// HTML, Markdown, plain text, RTF and ODT export from the editor document.
import type { JSONContent } from "@tiptap/core";
import TurndownService from "turndown";
import JSZip from "jszip";
import { themeById, PAGE_SIZES_MM, type DocSettings, type ImageInfo } from "../doc/model";
import { dataUrlToBytes, escapeXml, firstFont, toHex, toPoints } from "./style-utils";

// ---------- HTML ----------

export function exportHtml(bodyHtml: string, settings: DocSettings): string {
  const t = themeById(settings.theme);
  const m = settings.page.margins;
  return `<!DOCTYPE html>
<html lang="en-GB">
<head>
<meta charset="utf-8">
<meta name="generator" content="A.S.D Wordprocessing">
<title>${escapeXml(settings.title || "Document")}</title>
<style>
  @page { size: ${settings.page.size} ${settings.page.orientation}; margin: ${m.top}mm ${m.right}mm ${m.bottom}mm ${m.left}mm; }
  body { font-family: "${t.bodyFont}", serif; font-size: ${t.bodySize}pt; line-height: ${t.lineHeight}; max-width: 800px; margin: 2rem auto; padding: 0 1rem; color: #111; ${settings.columns > 1 ? `column-count: ${settings.columns}; column-gap: 1.25cm;` : ""} }
  h1, h2, h3, h4, h5, h6 { font-family: "${t.headingFont}", sans-serif; color: ${t.headingColor}; }
  table { border-collapse: collapse; width: 100%; }
  td, th { border: 1px solid #999; padding: 4px 8px; vertical-align: top; }
  th { background: #f2f2f2; }
  blockquote { margin-left: 2em; font-style: italic; color: #555; }
  img { max-width: 100%; }
  ins { color: #0a6e31; } del { color: #b10e1c; }
  .page-break { break-after: page; }
  .toc-title { font-weight: bold; font-size: 1.3em; }
  .toc-l2 { padding-left: 1.5em; } .toc-l3 { padding-left: 3em; } .toc-l4 { padding-left: 4.5em; }
</style>
</head>
<body>
${bodyHtml}
</body>
</html>`;
}

// ---------- Markdown ----------

export function exportMarkdown(bodyHtml: string): string {
  const td = new TurndownService({ headingStyle: "atx", bulletListMarker: "-", codeBlockStyle: "fenced", emDelimiter: "*" });
  td.addRule("strike", { filter: ["s", "del"] as never, replacement: (c) => `~~${c}~~` });
  td.addRule("pageBreak", { filter: (n) => (n as HTMLElement).hasAttribute?.("data-page-break"), replacement: () => "\n\n---\n\n" });
  td.addRule("tableCell", {
    filter: ["th", "td"],
    replacement: (content, node) => {
      const text = content.replace(/\n+/g, " ").trim().replace(/\|/g, "\\|");
      const isFirst = !(node as HTMLElement).previousElementSibling;
      return (isFirst ? "| " : " ") + text + " |";
    },
  });
  td.addRule("tableRow", {
    filter: "tr",
    replacement: (content, node) => {
      const row = (node as HTMLTableRowElement);
      let out = "\n" + content;
      const isHeader = row.parentElement?.firstElementChild === row;
      if (isHeader) out += "\n|" + Array.from(row.children).map(() => " --- |").join("");
      return out;
    },
  });
  td.addRule("table", { filter: "table", replacement: (c) => "\n\n" + c.trim() + "\n\n" });
  td.addRule("tableParts", { filter: ["thead", "tbody", "colgroup", "col"] as never, replacement: (c) => c });
  td.addRule("listItem", {
    filter: "li",
    replacement: (content, node) => {
      const parent = node.parentNode as HTMLElement;
      const index = Array.prototype.indexOf.call(parent.children, node);
      const start = Number(parent.getAttribute("start") || 1);
      const prefix = parent.nodeName === "OL" ? `${start + index}. ` : "- ";
      const body = content.replace(/^\n+/, "").replace(/\n+$/, "").replace(/\n{2,}/g, "\n").replace(/\n/gm, "\n" + " ".repeat(prefix.length));
      return prefix + body + (node.nextSibling ? "\n" : "");
    },
  });
  return td.turndown(bodyHtml).replace(/\n{3,}/g, "\n\n").trim() + "\n";
}

// ---------- RTF ----------

class RtfWriter {
  fonts: string[] = [];
  colors: string[] = [];
  font(name: string) {
    let i = this.fonts.indexOf(name);
    if (i < 0) i = this.fonts.push(name) - 1;
    return i;
  }
  color(hex: string) {
    let i = this.colors.indexOf(hex);
    if (i < 0) i = this.colors.push(hex) - 1;
    return i + 1; // colour 0 is "auto"
  }
}

function rtfText(s: string) {
  let out = "";
  for (const ch of s) {
    const code = ch.codePointAt(0)!;
    if (ch === "\\" || ch === "{" || ch === "}") out += "\\" + ch;
    else if (ch === "\n") out += "\\line ";
    else if (ch === "\t") out += "\\tab ";
    else if (code > 127) {
      if (code > 0xffff) {
        const hi = Math.floor((code - 0x10000) / 0x400) + 0xd800;
        const lo = ((code - 0x10000) % 0x400) + 0xdc00;
        out += `\\u${hi - 65536}?\\u${lo - 65536}?`;
      } else out += `\\u${code > 32767 ? code - 65536 : code}?`;
    } else out += ch;
  }
  return out;
}

export function exportRtf(doc: JSONContent, settings: DocSettings): string {
  const t = themeById(settings.theme);
  const w = new RtfWriter();
  const bodyFont = w.font(t.bodyFont);
  const headFont = w.font(t.headingFont);
  const headColor = w.color(toHex(t.headingColor) ?? "000000");
  const twip = (mm: number) => Math.round((mm / 25.4) * 1440);
  const [pw, ph] = PAGE_SIZES_MM[settings.page.size];
  const land = settings.page.orientation === "landscape";
  const m = settings.page.margins;
  const HEAD_SIZES = [0, 40, 32, 28, 24, 22, 22];

  const runs = (nodes: JSONContent[]): string =>
    nodes
      .map((n) => {
        if (n.type === "hardBreak") return "\\line ";
        if (n.type !== "text" || !n.text) return "";
        const marks = n.marks ?? [];
        if (marks.some((mk) => mk.type === "deletion")) return "";
        let fmt = "";
        for (const mk of marks) {
          if (mk.type === "bold") fmt += "\\b";
          if (mk.type === "italic") fmt += "\\i";
          if (mk.type === "underline") fmt += "\\ul";
          if (mk.type === "strike") fmt += "\\strike";
          if (mk.type === "subscript") fmt += "\\sub";
          if (mk.type === "superscript") fmt += "\\super";
          if (mk.type === "code") fmt += `\\f${w.font("Consolas")}`;
          if (mk.type === "highlight") fmt += `\\highlight${w.color(toHex(mk.attrs?.color) ?? "FFFF00")}`;
          if (mk.type === "textStyle") {
            const f = firstFont(mk.attrs?.fontFamily);
            const pt = toPoints(mk.attrs?.fontSize);
            const c = toHex(mk.attrs?.color);
            if (f) fmt += `\\f${w.font(f)}`;
            if (pt) fmt += `\\fs${Math.round(pt * 2)}`;
            if (c) fmt += `\\cf${w.color(c)}`;
          }
        }
        const link = marks.find((mk) => mk.type === "link")?.attrs?.href;
        const body = `{${fmt}${fmt ? " " : ""}${rtfText(n.text)}}`;
        if (link) return `{\\field{\\*\\fldinst{HYPERLINK "${rtfText(link)}"}}{\\fldrslt{\\ul\\cf${w.color("0563C1")} ${rtfText(n.text)}}}}`;
        return body;
      })
      .join("");

  const align = (n: JSONContent) => ({ center: "\\qc", right: "\\qr", justify: "\\qj" } as Record<string, string>)[n.attrs?.textAlign] ?? "\\ql";

  const blocks = (nodes: JSONContent[], indent = 0, prefix?: (i: number) => string): string =>
    nodes
      .map((n, i) => {
        switch (n.type) {
          case "paragraph":
            return `{\\pard${align(n)}\\li${indent}\\sa120 ${prefix ? rtfText(prefix(i)) + "\\tab " : ""}${runs(n.content ?? [])}\\par}\n`;
          case "heading": {
            const lvl = n.attrs?.level ?? 1;
            return `{\\pard${align(n)}\\sb240\\sa120\\keepn\\f${headFont}\\fs${HEAD_SIZES[lvl] ?? 24}\\b\\cf${headColor} ${runs(n.content ?? [])}\\par}\n`;
          }
          case "blockquote":
            return blocks(n.content ?? [], indent + 720);
          case "codeBlock":
            return `{\\pard\\li${indent}\\f${w.font("Consolas")}\\fs20 ${rtfText((n.content ?? []).map((c) => c.text).join(""))}\\par}\n`;
          case "bulletList":
          case "orderedList": {
            const ordered = n.type === "orderedList";
            const start = n.attrs?.start ?? 1;
            return (n.content ?? [])
              .map((item, idx) =>
                (item.content ?? [])
                  .map((child, ci) =>
                    child.type === "paragraph"
                      ? `{\\pard\\li${indent + 720}\\fi-360\\sa60 ${ci === 0 ? (ordered ? `${start + idx}.` : "\\bullet") + "\\tab " : ""}${runs(child.content ?? [])}\\par}\n`
                      : blocks([child], indent + 720),
                  )
                  .join(""),
              )
              .join("");
          }
          case "horizontalRule":
            return `{\\pard\\brdrb\\brdrs\\brdrw10\\brsp20 \\par}\n`;
          case "pageBreak":
            return `\\page\n`;
          case "table": {
            const rows = n.content ?? [];
            const cols = Math.max(1, ...rows.map((r) => (r.content ?? []).length));
            const width = ((land ? ph : pw) - m.left - m.right) / cols;
            return rows
              .map((r) => {
                let def = "\\trowd\\trgaph108";
                (r.content ?? []).forEach((_c, ci) => {
                  def += `\\clbrdrt\\brdrs\\clbrdrl\\brdrs\\clbrdrb\\brdrs\\clbrdrr\\brdrs\\cellx${twip(width * (ci + 1))}`;
                });
                const cells = (r.content ?? [])
                  .map((c) => `\\pard\\intbl ${c.type === "tableHeader" ? "\\b " : ""}${(c.content ?? []).map((p) => runs(p.content ?? [])).join("\\line ")}${c.type === "tableHeader" ? "\\b0" : ""}\\cell`)
                  .join("");
                return `${def}\n${cells}\\row\n`;
              })
              .join("") + "\\pard\n";
          }
          case "tableOfContents":
            return (
              `{\\pard\\f${headFont}\\fs32\\b Contents\\par}\n` +
              ((n.attrs?.items ?? []) as { level: number; text: string }[])
                .map((it) => `{\\pard\\li${(it.level - 1) * 360} ${rtfText(it.text)}\\par}\n`)
                .join("")
            );
          default:
            return n.content ? blocks(n.content, indent) : "";
        }
      })
      .join("");

  const body = blocks(doc.content ?? []);
  const hf = (s: string, kind: "header" | "footer") =>
    s ? `{\\${kind}\\pard\\qc\\fs18 ${rtfText(s).replace(/\{PAGE\}/g, "{\\field{\\*\\fldinst PAGE}}").replace(/\{PAGES\}/g, "{\\field{\\*\\fldinst NUMPAGES}}")}\\par}\n` : "";
  const footer = settings.footer || (settings.pageNumbers ? "Page {PAGE} of {PAGES}" : "");

  const fontTable = `{\\fonttbl${w.fonts.map((f, i) => `{\\f${i}\\fnil ${rtfText(f)};}`).join("")}}`;
  const colorTable = `{\\colortbl;${w.colors.map((h) => `\\red${parseInt(h.slice(0, 2), 16)}\\green${parseInt(h.slice(2, 4), 16)}\\blue${parseInt(h.slice(4, 6), 16)};`).join("")}}`;
  return (
    `{\\rtf1\\ansi\\ansicpg1252\\deff${bodyFont}\\uc1\n${fontTable}\n${colorTable}\n` +
    `\\paperw${twip(land ? ph : pw)}\\paperh${twip(land ? pw : ph)}${land ? "\\landscape" : ""}` +
    `\\margt${twip(m.top)}\\margr${twip(m.right)}\\margb${twip(m.bottom)}\\margl${twip(m.left)}` +
    `${settings.columns > 1 ? `\\cols${settings.columns}` : ""}\n` +
    `\\f${bodyFont}\\fs${Math.round(t.bodySize * 2)}\n` +
    hf(settings.header, "header") + hf(footer, "footer") +
    body +
    "}"
  );
}

// ---------- ODT (OpenDocument Text) ----------

export async function exportOdt(doc: JSONContent, settings: DocSettings, sizer: (src: string) => ImageInfo | undefined): Promise<string> {
  const t = themeById(settings.theme);
  const zip = new JSZip();
  zip.file("mimetype", "application/vnd.oasis.opendocument.text", { compression: "STORE" });

  const autoStyles = new Map<string, string>(); // props -> style name
  const textStyle = (props: string) => {
    if (!props) return "";
    let name = autoStyles.get(props);
    if (!name) {
      name = `T${autoStyles.size + 1}`;
      autoStyles.set(props, name);
    }
    return name;
  };
  const paraAlignStyles = new Set<string>();
  const images: { path: string; bytes: Uint8Array; mime: string }[] = [];
  let listId = 0;

  const span = (n: JSONContent): string => {
    if (n.type === "hardBreak") return "<text:line-break/>";
    if (n.type === "image") return imageFrame(n, true);
    if (n.type !== "text" || !n.text) return "";
    const marks = n.marks ?? [];
    if (marks.some((m) => m.type === "deletion")) return "";
    let props = "";
    for (const m of marks) {
      if (m.type === "bold") props += ' fo:font-weight="bold"';
      if (m.type === "italic") props += ' fo:font-style="italic"';
      if (m.type === "underline") props += ' style:text-underline-style="solid" style:text-underline-width="auto" style:text-underline-color="font-color"';
      if (m.type === "strike") props += ' style:text-line-through-style="solid"';
      if (m.type === "subscript") props += ' style:text-position="sub 58%"';
      if (m.type === "superscript") props += ' style:text-position="super 58%"';
      if (m.type === "code") props += ' style:font-name="Consolas" fo:font-family="Consolas"';
      if (m.type === "highlight") props += ` fo:background-color="#${toHex(m.attrs?.color) ?? "FFFF00"}"`;
      if (m.type === "textStyle") {
        const f = firstFont(m.attrs?.fontFamily);
        const pt = toPoints(m.attrs?.fontSize);
        const c = toHex(m.attrs?.color);
        if (f) props += ` fo:font-family="${escapeXml(f)}"`;
        if (pt) props += ` fo:font-size="${pt}pt"`;
        if (c) props += ` fo:color="#${c}"`;
      }
    }
    const text = escapeXml(n.text).replace(/ {2,}/g, (s) => ` <text:s text:c="${s.length - 1}"/>`).replace(/\t/g, "<text:tab/>");
    const style = textStyle(props);
    let out = style ? `<text:span text:style-name="${style}">${text}</text:span>` : text;
    const link = marks.find((m) => m.type === "link")?.attrs?.href;
    if (link) out = `<text:a xlink:type="simple" xlink:href="${escapeXml(link)}">${out}</text:a>`;
    return out;
  };

  const imageFrame = (n: JSONContent, inline: boolean): string => {
    const parsed = dataUrlToBytes(n.attrs?.src ?? "");
    if (!parsed) return "";
    const ext = parsed.mime.split("/")[1]?.replace("jpeg", "jpg") ?? "png";
    const path = `Pictures/image${images.length + 1}.${ext}`;
    images.push({ path, bytes: parsed.bytes, mime: parsed.mime });
    const natural = sizer(n.attrs?.src) ?? { width: 400, height: 300 };
    let wpx = Number(n.attrs?.width) || natural.width;
    let hpx = (wpx / natural.width) * natural.height;
    const max = 600;
    if (wpx > max) {
      hpx = (max / wpx) * hpx;
      wpx = max;
    }
    const frame = `<draw:frame text:anchor-type="${inline ? "as-char" : "paragraph"}" svg:width="${(wpx / 96).toFixed(3)}in" svg:height="${(hpx / 96).toFixed(3)}in"><draw:image xlink:href="${path}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/></draw:frame>`;
    return frame;
  };

  const para = (n: JSONContent, base = "Standard") => {
    const al = n.attrs?.textAlign;
    let style = base;
    if (al && al !== "left") {
      style = `${base}_${al}`;
      paraAlignStyles.add(`${base}|${al}`);
    }
    return `<text:p text:style-name="${style}">${(n.content ?? []).map(span).join("")}</text:p>`;
  };

  const blocks = (nodes: JSONContent[], base = "Standard"): string =>
    nodes
      .map((n) => {
        switch (n.type) {
          case "paragraph":
            return para(n, base);
          case "heading": {
            const lvl = n.attrs?.level ?? 1;
            return `<text:h text:style-name="Heading_20_${lvl}" text:outline-level="${lvl}">${(n.content ?? []).map(span).join("")}</text:h>`;
          }
          case "blockquote":
            return blocks(n.content ?? [], "Quotations");
          case "codeBlock":
            return (n.content ?? []).map((c) => c.text ?? "").join("").split("\n").map((l) => `<text:p text:style-name="Preformatted_20_Text">${escapeXml(l)}</text:p>`).join("");
          case "bulletList":
          case "orderedList":
            listId++;
            return `<text:list text:style-name="${n.type === "orderedList" ? "L_num" : "L_bul"}" xml:id="list${listId}">${(n.content ?? []).map((li) => `<text:list-item>${blocks(li.content ?? [], base)}</text:list-item>`).join("")}</text:list>`;
          case "horizontalRule":
            return `<text:p text:style-name="Horizontal_20_Line"/>`;
          case "pageBreak":
            return `<text:p text:style-name="PageBreak"/>`;
          case "image":
            return `<text:p text:style-name="Center">${imageFrame(n, false)}</text:p>`;
          case "table": {
            const rows = n.content ?? [];
            const cols = Math.max(1, ...rows.map((r) => (r.content ?? []).reduce((a, c) => a + (c.attrs?.colspan ?? 1), 0)));
            return `<table:table table:style-name="Tbl"><table:table-column table:number-columns-repeated="${cols}"/>${rows
              .map(
                (r) =>
                  `<table:table-row>${(r.content ?? [])
                    .map((c) => {
                      const span = (c.attrs?.colspan ?? 1) > 1 ? ` table:number-columns-spanned="${c.attrs!.colspan}"` : "";
                      const inner = blocks(c.content ?? [], c.type === "tableHeader" ? "Table_20_Heading" : "Table_20_Contents") || "<text:p/>";
                      const covered = (c.attrs?.colspan ?? 1) > 1 ? "<table:covered-table-cell/>".repeat(c.attrs!.colspan - 1) : "";
                      return `<table:table-cell table:style-name="Cell" office:value-type="string"${span}>${inner}</table:table-cell>${covered}`;
                    })
                    .join("")}</table:table-row>`,
              )
              .join("")}</table:table>`;
          }
          case "tableOfContents":
            return (
              `<text:h text:style-name="Heading_20_1" text:outline-level="1">Contents</text:h>` +
              ((n.attrs?.items ?? []) as { level: number; text: string }[])
                .map((it) => `<text:p text:style-name="Contents_${Math.min(4, it.level)}">${escapeXml(it.text)}</text:p>`)
                .join("")
            );
          default:
            return n.content ? blocks(n.content, base) : "";
        }
      })
      .join("");

  const body = blocks(doc.content ?? []);
  const NS =
    'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" ' +
    'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" ' +
    'xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" ' +
    'xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" ' +
    'xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" xmlns:dc="http://purl.org/dc/elements/1.1/" office:version="1.3"';

  const auto =
    [...autoStyles].map(([props, name]) => `<style:style style:name="${name}" style:family="text"><style:text-properties${props}/></style:style>`).join("") +
    [...paraAlignStyles]
      .map((k) => {
        const [base, al] = k.split("|");
        const fo = al === "center" ? "center" : al === "right" ? "end" : al === "justify" ? "justify" : "start";
        return `<style:style style:name="${base}_${al}" style:family="paragraph" style:parent-style-name="${base}"><style:paragraph-properties fo:text-align="${fo}"/></style:style>`;
      })
      .join("") +
    `<style:style style:name="PageBreak" style:family="paragraph" style:parent-style-name="Standard"><style:paragraph-properties fo:break-after="page"/></style:style>` +
    `<style:style style:name="Center" style:family="paragraph" style:parent-style-name="Standard"><style:paragraph-properties fo:text-align="center"/></style:style>` +
    `<style:style style:name="Tbl" style:family="table"><style:table-properties style:width="100%" table:align="margins"/></style:style>` +
    `<style:style style:name="Cell" style:family="table-cell"><style:table-cell-properties fo:padding="0.05in" fo:border="0.5pt solid #999999"/></style:style>` +
    `<text:list-style style:name="L_bul">${[1, 2, 3, 4, 5, 6].map((l) => `<text:list-level-style-bullet text:level="${l}" text:bullet-char="${["•", "◦", "▪"][(l - 1) % 3]}"><style:list-level-properties text:list-level-position-and-space-mode="label-alignment"><style:list-level-label-alignment text:label-followed-by="listtab" fo:text-indent="-0.25in" fo:margin-left="${(l * 0.5).toFixed(2)}in"/></style:list-level-properties></text:list-level-style-bullet>`).join("")}</text:list-style>` +
    `<text:list-style style:name="L_num">${[1, 2, 3, 4, 5, 6].map((l) => `<text:list-level-style-number text:level="${l}" style:num-suffix="." style:num-format="${["1", "a", "i"][(l - 1) % 3]}"><style:list-level-properties text:list-level-position-and-space-mode="label-alignment"><style:list-level-label-alignment text:label-followed-by="listtab" fo:text-indent="-0.25in" fo:margin-left="${(l * 0.5).toFixed(2)}in"/></style:list-level-properties></text:list-level-style-number>`).join("")}</text:list-style>`;

  const content = `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${NS}><office:automatic-styles>${auto}</office:automatic-styles><office:body><office:text>${body}</office:text></office:body></office:document-content>`;

  const [pw, ph] = PAGE_SIZES_MM[settings.page.size];
  const land = settings.page.orientation === "landscape";
  const mg = settings.page.margins;
  const hfText = (s: string) =>
    escapeXml(s).replace(/\{PAGE\}/g, '<text:page-number text:select-page="current"/>').replace(/\{PAGES\}/g, "<text:page-count/>");
  const footer = settings.footer || (settings.pageNumbers ? "Page {PAGE} of {PAGES}" : "");
  const heading = (l: number, size: number) =>
    `<style:style style:name="Heading_20_${l}" style:display-name="Heading ${l}" style:family="paragraph" style:parent-style-name="Standard" style:next-style-name="Standard" style:default-outline-level="${l}"><style:paragraph-properties fo:margin-top="0.17in" fo:margin-bottom="0.08in" fo:keep-with-next="always"/><style:text-properties fo:font-family="${escapeXml(t.headingFont)}" fo:font-size="${size}pt" fo:font-weight="bold" fo:color="${t.headingColor}"/></style:style>`;

  const styles = `<?xml version="1.0" encoding="UTF-8"?><office:document-styles ${NS}>
<office:styles>
<style:default-style style:family="paragraph"><style:paragraph-properties fo:line-height="${Math.round(t.lineHeight * 100)}%"/><style:text-properties fo:font-family="${escapeXml(t.bodyFont)}" fo:font-size="${t.bodySize}pt" fo:language="en" fo:country="GB"/></style:default-style>
<style:style style:name="Standard" style:family="paragraph"><style:paragraph-properties fo:margin-bottom="0.08in"/></style:style>
${[1, 2, 3, 4, 5, 6].map((l) => heading(l, [20, 16, 14, 12, 11, 11][l - 1])).join("")}
<style:style style:name="Quotations" style:family="paragraph" style:parent-style-name="Standard"><style:paragraph-properties fo:margin-left="0.5in" fo:margin-right="0.5in"/><style:text-properties fo:font-style="italic" fo:color="#555555"/></style:style>
<style:style style:name="Preformatted_20_Text" style:display-name="Preformatted Text" style:family="paragraph"><style:text-properties fo:font-family="Consolas" fo:font-size="10pt"/></style:style>
<style:style style:name="Table_20_Contents" style:display-name="Table Contents" style:family="paragraph" style:parent-style-name="Standard"/>
<style:style style:name="Table_20_Heading" style:display-name="Table Heading" style:family="paragraph" style:parent-style-name="Standard"><style:text-properties fo:font-weight="bold"/></style:style>
<style:style style:name="Horizontal_20_Line" style:display-name="Horizontal Line" style:family="paragraph"><style:paragraph-properties fo:border-bottom="0.5pt solid #999999" fo:padding="0in"/></style:style>
${[1, 2, 3, 4].map((l) => `<style:style style:name="Contents_${l}" style:family="paragraph" style:parent-style-name="Standard"><style:paragraph-properties fo:margin-left="${((l - 1) * 0.25).toFixed(2)}in"/></style:style>`).join("")}
<style:style style:name="HF" style:family="paragraph"><style:paragraph-properties fo:text-align="center"/><style:text-properties fo:font-size="9pt" fo:color="#666666"/></style:style>
</office:styles>
<office:automatic-styles>
<style:page-layout style:name="PL"><style:page-layout-properties fo:page-width="${land ? ph : pw}mm" fo:page-height="${land ? pw : ph}mm" style:print-orientation="${land ? "landscape" : "portrait"}" fo:margin-top="${mg.top}mm" fo:margin-right="${mg.right}mm" fo:margin-bottom="${mg.bottom}mm" fo:margin-left="${mg.left}mm">${settings.columns > 1 ? `<style:columns fo:column-count="${settings.columns}" fo:column-gap="0.5in"/>` : ""}</style:page-layout-properties></style:page-layout>
</office:automatic-styles>
<office:master-styles><style:master-page style:name="Standard" style:page-layout-name="PL">${settings.header ? `<style:header><text:p text:style-name="HF">${hfText(settings.header)}</text:p></style:header>` : ""}${footer ? `<style:footer><text:p text:style-name="HF">${hfText(footer)}</text:p></style:footer>` : ""}</style:master-page></office:master-styles>
</office:document-styles>`;

  const meta = `<?xml version="1.0" encoding="UTF-8"?><office:document-meta ${NS}><office:meta><meta:generator>A.S.D Wordprocessing</meta:generator><dc:title>${escapeXml(settings.title)}</dc:title><dc:creator>${escapeXml(settings.author)}</dc:creator></office:meta></office:document-meta>`;

  zip.file("content.xml", content);
  zip.file("styles.xml", styles);
  zip.file("meta.xml", meta);
  for (const img of images) zip.file(img.path, img.bytes);
  zip.file(
    "META-INF/manifest.xml",
    `<?xml version="1.0" encoding="UTF-8"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">` +
      `<manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.text"/>` +
      `<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>` +
      `<manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/>` +
      `<manifest:file-entry manifest:full-path="meta.xml" manifest:media-type="text/xml"/>` +
      images.map((i) => `<manifest:file-entry manifest:full-path="${i.path}" manifest:media-type="${i.mime}"/>`).join("") +
      `</manifest:manifest>`,
  );
  return zip.generateAsync({ type: "base64", mimeType: "application/vnd.oasis.opendocument.text" });
}
