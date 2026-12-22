// HTML, Markdown, plain text, RTF and ODT export from the editor document.
import type { JSONContent } from "@tiptap/core";
import TurndownService from "turndown";
import JSZip from "jszip";
import { latexToMathml, latexToText } from "../doc/math";
import { themeOf, themeCss, lineFactor, hfLayout, blockStyle, DEFAULT_SPACE_AFTER, STYLE_KEYS, PAGE_SIZES_MM, type DocSettings, type ImageInfo, type StyleKey, type TocItem } from "../doc/model";
import { dataUrlToBytes, escapeXml, firstFont, toHex, toPoints } from "./style-utils";

// ---------- HTML ----------

export function exportHtml(bodyHtml: string, settings: DocSettings): string {
  const t = themeOf(settings);
  const m = settings.page.margins;
  return `<!DOCTYPE html>
<html lang="en-GB">
<head>
<meta charset="utf-8">
<meta name="generator" content="A.S.D Wordprocessing">
<title>${escapeXml(settings.title || "Document")}</title>
<style>
  @page { size: ${settings.page.size} ${settings.page.orientation}; margin: ${m.top}mm ${m.right}mm ${m.bottom}mm ${m.left}mm; }
  body { font-family: "${t.bodyFont}", serif; font-size: ${t.bodySize}pt; line-height: ${(t.lineHeight * lineFactor(t.bodyFont)).toFixed(3)}; max-width: 800px; margin: 2rem auto; padding: 0 1rem; color: #111; ${settings.columns > 1 ? `column-count: ${settings.columns}; column-gap: 1.25cm;` : ""} }
  ${themeCss(t, "body")}
  body { --lf: ${lineFactor(t.bodyFont)}; tab-size: 36pt; } p { white-space: pre-wrap; margin: 0 0 ${t.spaceAfter ?? DEFAULT_SPACE_AFTER}pt; }
  table { border-collapse: collapse; width: 100%; }
  table[data-no-borders] td, table[data-no-borders] th { border: 0; }
  td, th { border: 1px solid #999; padding: 4px 8px; vertical-align: top; }
  th { background: #f2f2f2; }
  blockquote { margin-left: 2em; font-style: italic; color: #555; }
  img { max-width: 100%; }
  ins { color: #0a6e31; } del { color: #b10e1c; }
  .page-break { break-after: page; }
  .toc-item { display: flex; justify-content: space-between; }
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

/** A list item's label, for formats where it's written out as text. */
function listLabel(type: string | null | undefined, n: number): string {
  if (type === "a" || type === "A") {
    const s = String.fromCharCode(97 + ((n - 1) % 26)).repeat(Math.floor((n - 1) / 26) + 1);
    return type === "A" ? s.toUpperCase() : s;
  }
  if (type === "i" || type === "I") {
    let s = "";
    for (const [v, r] of [[1000, "m"], [900, "cm"], [500, "d"], [400, "cd"], [100, "c"], [90, "xc"], [50, "l"], [40, "xl"], [10, "x"], [9, "ix"], [5, "v"], [4, "iv"], [1, "i"]] as const)
      while (n >= v) { s += r; n -= v; }
    return type === "I" ? s.toUpperCase() : s;
  }
  return String(n);
}

export function exportRtf(doc: JSONContent, settings: DocSettings, sizer: (src: string) => ImageInfo | undefined = () => undefined): string {
  const t = themeOf(settings);
  const w = new RtfWriter();
  const bodyFont = w.font(t.bodyFont);
  const headFont = w.font(t.headingFont);
  const twip = (mm: number) => Math.round((mm / 25.4) * 1440);
  const [pw, ph] = PAGE_SIZES_MM[settings.page.size];
  const land = settings.page.orientation === "landscape";
  const m = settings.page.margins;
  // A named style (heading, title, subtitle) written out as RTF formatting.
  const styled = (key: StyleKey) => {
    const st = blockStyle(t, key);
    return `\\sb${st.before * 20}\\sa${st.after * 20}${key[0] === "h" ? "\\keepn" : ""}\\f${w.font(st.font)}\\fs${Math.round(st.size * 2)}${st.bold ? "\\b" : ""}${st.italic ? "\\i" : ""}\\cf${w.color(toHex(st.color) ?? "000000")}`;
  };
  // Indents and spacing set on the paragraph itself. Later codes replace earlier ones.
  const para = (n: JSONContent, base = 0) => {
    const a = n.attrs ?? {};
    const tw = (v: number) => Math.round(v * 20);
    let o = "";
    if (a.indentLeft != null || base) o += `\\li${base + tw(a.indentLeft ?? 0)}`;
    if (a.indentRight != null) o += `\\ri${tw(a.indentRight)}`;
    if (a.firstLine != null) o += `\\fi${tw(a.firstLine)}`;
    if (a.spaceBefore != null) o += `\\sb${tw(a.spaceBefore)}`;
    if (a.spaceAfter != null) o += `\\sa${tw(a.spaceAfter)}`;
    if (a.lineSpacing) o += /pt$/.test(a.lineSpacing) ? `\\sl-${tw(parseFloat(a.lineSpacing))}\\slmult0` : `\\sl${Math.round(+a.lineSpacing * 240)}\\slmult1`;
    if (a.pageBreakBefore) o += "\\pagebb";
    return o;
  };
  const after = Math.round((t.spaceAfter ?? DEFAULT_SPACE_AFTER) * 20);

  const runs = (nodes: JSONContent[]): string =>
    nodes
      .map((n) => {
        if (n.type === "hardBreak") return "\\line ";
        if (n.type === "equation") return `{\\i ${rtfText(latexToText(n.attrs?.latex ?? ""))}}`;
        if (n.type === "footnote") return `{\\super\\chftn}{\\footnote\\pard\\plain\\f${bodyFont}\\fs20{\\super\\chftn} ${rtfText(n.attrs?.text ?? "")}}`;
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
          if (mk.type === "caps") fmt += mk.attrs?.kind === "small" ? "\\scaps" : "\\caps";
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

  /** The code for a picture, at a width in pixels (0 for its own). */
  const picture = (src: string, width: number): string => {
    const pic = dataUrlToBytes(src);
    const kind = pic && ({ "image/png": "pngblip", "image/jpeg": "jpegblip", "image/jpg": "jpegblip" } as Record<string, string>)[pic.mime];
    if (!pic || !kind) return "";
    const natural = sizer(src) ?? { width: 400, height: 300 };
    const w96 = Math.min(width || natural.width, (((land ? ph : pw) - m.left - m.right) / 25.4) * 96);
    const hex = Array.from(pic.bytes, (b) => b.toString(16).padStart(2, "0")).join("");
    return `\\pict\\${kind}\\picw${natural.width}\\pich${natural.height}\\picwgoal${Math.round(w96 * 15)}\\pichgoal${Math.round((w96 / natural.width) * natural.height * 15)} ${hex}`;
  };

  const blocks = (nodes: JSONContent[], indent = 0, prefix?: (i: number) => string): string =>
    nodes
      .map((n, i) => {
        switch (n.type) {
          case "paragraph":
            return `{\\pard${align(n)}\\li${indent}\\sa${after}${n.attrs?.styleName ? styled(n.attrs.styleName) : ""}${para(n, indent)} ${prefix ? rtfText(prefix(i)) + "\\tab " : ""}${runs(n.content ?? [])}\\par}\n`;
          case "heading": {
            const lvl = n.attrs?.level ?? 1;
            return `{\\pard${align(n)}${styled(`h${lvl}` as StyleKey)}${para(n)} ${runs(n.content ?? [])}\\par}\n`;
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
                      ? `{\\pard\\li${indent + 720}${ci === 0 ? "\\fi-360" : ""}\\sa40 ${ci === 0 ? (ordered ? `${listLabel(n.attrs?.type, start + idx)}.` : "\\bullet") + "\\tab " : ""}${runs(child.content ?? [])}\\par}\n`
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
          case "image": {
            const code = picture(n.attrs?.src ?? "", Number(n.attrs?.width) || 0);
            if (!code) return "";
            const al = ({ center: "\\qc", right: "\\qr" } as Record<string, string>)[n.attrs?.wrap ?? n.attrs?.align] ?? "\\ql";
            return `{\\pard${al}\\sa${after}{${code}}\\par}\n`;
          }
          case "table": {
            const rows = n.content ?? [];
            const cols = Math.max(1, ...rows.map((r) => (r.content ?? []).length));
            const width = ((land ? ph : pw) - m.left - m.right) / cols;
            const line = n.attrs?.borders === false ? "" : "\\clbrdrt\\brdrs\\clbrdrl\\brdrs\\clbrdrb\\brdrs\\clbrdrr\\brdrs";
            return rows
              .map((r) => {
                let def = "\\trowd\\trgaph108";
                let edge = 0;
                (r.content ?? []).forEach((c) => {
                  const own: number[] | undefined = c.attrs?.colwidth;
                  edge += own ? own.reduce((a, x) => a + x * 15, 0) : twip(width * (c.attrs?.colspan ?? 1));
                  const fill = toHex(c.attrs?.background);
                  def += `${line}${fill ? `\\clcbpat${w.color(fill)}` : ""}\\cellx${edge}`;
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
              ((n.attrs?.items ?? []) as TocItem[])
                .map((it) => `{\\pard\\li${(it.level - 1) * 360} ${rtfText(it.text)}${it.page ? `\\tab ${it.page}` : ""}\\par}\n`)
                .join("")
            );
          default:
            return n.content ? blocks(n.content, indent) : "";
        }
      })
      .join("");

  const body = blocks(doc.content ?? []);
  const Q = { left: "\\ql", center: "\\qc", right: "\\qr" };
  const hf = (kind: "header" | "footer", first = false) => {
    const l = hfLayout(settings, kind, first);
    const s = l.text;
    const pic = l.picture ? picture(l.picture.src, (l.picture.width / 25.4) * 96) : "";
    if (!s && !pic) return "";
    return `{\\${kind}${first ? "f" : ""}${pic ? `\\pard${Q[l.picture!.align]}{${pic}}\\par` : ""}\\pard${Q[l.align]}\\fs18 ${rtfText(s).replace(/\{PAGE\}/g, "{\\field{\\*\\fldinst PAGE}}").replace(/\{PAGES\}/g, "{\\field{\\*\\fldinst NUMPAGES}}")}\\par}\n`;
  };
  const firstPage = settings.differentFirst ? `\\titlepg\n${hf("header", true)}${hf("footer", true)}` : "";

  // How far the header and footer sit from the edge of the paper.
  const edges = { header: hfLayout(settings, "header"), footer: hfLayout(settings, "footer") };
  const hfDistance = `\\headery${twip(edges.header.picture ? edges.header.picture.top : m.top * 0.45)}\\footery${twip(edges.footer.picture ? Math.max(2, m.bottom - edges.footer.bottom!) : m.bottom * 0.45)}`;

  const fontTable = `{\\fonttbl${w.fonts.map((f, i) => `{\\f${i}\\fnil ${rtfText(f)};}`).join("")}}`;
  const colorTable = `{\\colortbl;${w.colors.map((h) => `\\red${parseInt(h.slice(0, 2), 16)}\\green${parseInt(h.slice(2, 4), 16)}\\blue${parseInt(h.slice(4, 6), 16)};`).join("")}}`;
  return (
    `{\\rtf1\\ansi\\ansicpg1252\\deff${bodyFont}\\uc1\n${fontTable}\n${colorTable}\n` +
    `\\paperw${twip(land ? ph : pw)}\\paperh${twip(land ? pw : ph)}${land ? "\\landscape" : ""}` +
    `\\margt${twip(m.top)}\\margr${twip(m.right)}\\margb${twip(m.bottom)}\\margl${twip(m.left)}${hfDistance}` +
    `${settings.columns > 1 ? `\\cols${settings.columns}` : ""}\n` +
    `\\f${bodyFont}\\fs${Math.round(t.bodySize * 2)}\n` +
    hf("header") + hf("footer") + firstPage +
    body +
    "}"
  );
}

// ---------- ODT (OpenDocument Text) ----------

export async function exportOdt(doc: JSONContent, settings: DocSettings, sizer: (src: string) => ImageInfo | undefined): Promise<string> {
  const t = themeOf(settings);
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
  const paraStyles = new Map<string, string>(); // base|props -> style name
  const cellStyles = new Map<string, string>(); // properties -> style name
  const images: { path: string; bytes: Uint8Array; mime: string }[] = [];
  let listId = 0;
  let notes = 0;
  const tableWidths = new Set<number>();
  const listTypes = new Set<string>();
  const colStyles = new Map<number, string>(); // width in px -> style name

  const formulas: string[] = [];
  let floats = "";
  const span = (n: JSONContent): string => {
    if (n.type === "hardBreak") return "<text:line-break/>";
    if (n.type === "equation") {
      formulas.push(latexToMathml(n.attrs?.latex ?? "", !!n.attrs?.display).replace(/^<math(?![^>]*xmlns)/, '<math xmlns="http://www.w3.org/1998/Math/MathML"'));
      return `<draw:frame draw:style-name="Formula" text:anchor-type="as-char"><draw:object xlink:href="./Formula${formulas.length}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/></draw:frame>`;
    }
    if (n.type === "image") return imageFrame(n, true);
    if (n.type === "footnote") {
      const i = ++notes;
      return `<text:note text:id="ftn${i}" text:note-class="footnote"><text:note-citation>${i}</text:note-citation><text:note-body><text:p text:style-name="Footnote">${escapeXml(n.attrs?.text ?? "")}</text:p></text:note-body></text:note>`;
    }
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
      if (m.type === "caps") props += m.attrs?.kind === "small" ? ' fo:font-variant="small-caps"' : ' fo:text-transform="uppercase"';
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
    const frame = `<draw:frame${inline ? "" : ` draw:style-name="Wrap${n.attrs?.wrap}"`} text:anchor-type="${inline ? "as-char" : "paragraph"}" svg:width="${(wpx / 96).toFixed(3)}in" svg:height="${(hpx / 96).toFixed(3)}in"><draw:image xlink:href="${path}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/></draw:frame>`;
    return frame;
  };

  /** The name of an automatic paragraph style for the alignment, indents and spacing set on a paragraph. */
  const paraStyle = (n: JSONContent, base: string) => {
    const a = n.attrs ?? {};
    let props = "";
    if (a.textAlign && a.textAlign !== "left") props += ` fo:text-align="${({ center: "center", right: "end", justify: "justify" } as Record<string, string>)[a.textAlign] ?? "start"}"`;
    for (const [k, css] of [["indentLeft", "margin-left"], ["indentRight", "margin-right"], ["firstLine", "text-indent"], ["spaceBefore", "margin-top"], ["spaceAfter", "margin-bottom"]] as const)
      if (a[k] != null) props += ` fo:${css}="${a[k]}pt"`;
    if (a.lineSpacing) props += ` fo:line-height="${/pt$/.test(a.lineSpacing) ? a.lineSpacing : `${Math.round(+a.lineSpacing * 100)}%`}"`;
    if (a.pageBreakBefore) props += ' fo:break-before="page"';
    if (!props) return base;
    const key = `${base}|${props}`;
    let name = paraStyles.get(key);
    if (!name) paraStyles.set(key, (name = `P${paraStyles.size + 1}`));
    return name;
  };
  /** Pictures with text round them belong to the next paragraph. */
  const takeFloats = () => { const f = floats; floats = ""; return f; };
  const para = (n: JSONContent, base = "Standard") => {
    const named = n.attrs?.styleName === "title" ? "Title" : n.attrs?.styleName === "subtitle" ? "Subtitle" : base;
    return `<text:p text:style-name="${paraStyle(n, named)}">${takeFloats()}${(n.content ?? []).map(span).join("")}</text:p>`;
  };

  const blocks = (nodes: JSONContent[], base = "Standard"): string =>
    nodes
      .map((n) => {
        switch (n.type) {
          case "paragraph":
            return para(n, base);
          case "heading": {
            const lvl = n.attrs?.level ?? 1;
            return `<text:h text:style-name="${paraStyle(n, `Heading_20_${lvl}`)}" text:outline-level="${lvl}">${takeFloats()}${(n.content ?? []).map(span).join("")}</text:h>`;
          }
          case "blockquote":
            return blocks(n.content ?? [], "Quotations");
          case "codeBlock":
            return (n.content ?? []).map((c) => c.text ?? "").join("").split("\n").map((l) => `<text:p text:style-name="Preformatted_20_Text">${escapeXml(l)}</text:p>`).join("");
          case "bulletList":
          case "orderedList": {
            listId++;
            const type = n.type === "orderedList" ? (n.attrs?.type as string) || "" : "";
            if (type) listTypes.add(type);
            const first = n.type === "orderedList" && (n.attrs?.start ?? 1) !== 1 ? ` text:start-value="${n.attrs!.start}"` : "";
            return `<text:list text:style-name="${n.type === "orderedList" ? `L_num${type}` : "L_bul"}" xml:id="list${listId}">${(n.content ?? []).map((li, i) => `<text:list-item${i ? "" : first}>${blocks(li.content ?? [], base)}</text:list-item>`).join("")}</text:list>`;
          }
          case "horizontalRule":
            return `<text:p text:style-name="Horizontal_20_Line"/>`;
          case "pageBreak":
            return `<text:p text:style-name="PageBreak"/>`;
          case "image":
            if (n.attrs?.wrap) { floats += imageFrame(n, false); return ""; }
            return `<text:p text:style-name="${({ center: "Center", right: "Right" } as Record<string, string>)[n.attrs?.align] ?? "Standard"}">${imageFrame(n, true)}</text:p>`;
          case "table": {
            const rows = n.content ?? [];
            const cols = Math.max(1, ...rows.map((r) => (r.content ?? []).reduce((a, c) => a + (c.attrs?.colspan ?? 1), 0)));
            // Set widths come from the first row that covers every column.
            const widths = rows.map((r) => (r.content ?? []).flatMap((c) => (c.attrs?.colwidth as number[] | null) ?? [])).find((w) => w.length === cols && w.every(Boolean));
            const column = (w: number) => {
              if (!colStyles.has(w)) colStyles.set(w, `Col${colStyles.size + 1}`);
              return `<table:table-column table:style-name="${colStyles.get(w)}"/>`;
            };
            const total = widths?.reduce((a, w) => a + w, 0);
            if (total) tableWidths.add(total);
            return `${settle()}<table:table table:style-name="${total ? `Tbl${total}` : "Tbl"}">${widths ? widths.map(column).join("") : `<table:table-column table:number-columns-repeated="${cols}"/>`}${rows
              .map(
                (r) =>
                  `<table:table-row>${(r.content ?? [])
                    .map((c) => {
                      const span = (c.attrs?.colspan ?? 1) > 1 ? ` table:number-columns-spanned="${c.attrs!.colspan}"` : "";
                      const inner = blocks(c.content ?? [], c.type === "tableHeader" ? "Table_20_Heading" : "Table_20_Contents") || "<text:p/>";
                      const covered = (c.attrs?.colspan ?? 1) > 1 ? "<table:covered-table-cell/>".repeat(c.attrs!.colspan - 1) : "";
                      const fill = toHex(c.attrs?.background);
                      const look = (n.attrs?.borders === false ? ' fo:border="none"' : ' fo:border="0.5pt solid #999999"') + (fill ? ` fo:background-color="#${fill}"` : "");
                      if (!cellStyles.has(look)) cellStyles.set(look, `Cell${cellStyles.size + 1}`);
                      return `<table:table-cell table:style-name="${cellStyles.get(look)}" office:value-type="string"${span}>${inner}</table:table-cell>${covered}`;
                    })
                    .join("")}</table:table-row>`,
              )
              .join("")}</table:table>`;
          }
          case "tableOfContents":
            return (
              `<text:h text:style-name="Heading_20_1" text:outline-level="1">Contents</text:h>` +
              ((n.attrs?.items ?? []) as TocItem[])
                .map((it) => `<text:p text:style-name="Contents_${Math.min(4, it.level)}">${escapeXml(it.text)}${it.page ? `<text:tab/>${it.page}` : ""}</text:p>`)
                .join("")
            );
          default:
            return n.content ? blocks(n.content, base) : "";
        }
      })
      .join("");

  const settle = () => (floats ? `<text:p text:style-name="Standard">${takeFloats()}</text:p>` : "");
  const body = blocks(doc.content ?? []) + settle();
  const NS =
    'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" ' +
    'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" ' +
    'xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" ' +
    'xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" ' +
    'xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" xmlns:dc="http://purl.org/dc/elements/1.1/" office:version="1.3"';

  const auto =
    [...autoStyles].map(([props, name]) => `<style:style style:name="${name}" style:family="text"><style:text-properties${props}/></style:style>`).join("") +
    [...paraStyles]
      .map(([k, name]) => `<style:style style:name="${name}" style:family="paragraph" style:parent-style-name="${k.slice(0, k.indexOf("|"))}"><style:paragraph-properties${k.slice(k.indexOf("|") + 1)}/></style:style>`)
      .join("") +
    [...cellStyles].map(([props, name]) => `<style:style style:name="${name}" style:family="table-cell"><style:table-cell-properties fo:padding="0.05in"${props}/></style:style>`).join("") +
    `<style:style style:name="PageBreak" style:family="paragraph" style:parent-style-name="Standard"><style:paragraph-properties fo:break-after="page"/></style:style>` +
    `<style:style style:name="Center" style:family="paragraph" style:parent-style-name="Standard"><style:paragraph-properties fo:text-align="center"/></style:style>` +
    `<style:style style:name="Right" style:family="paragraph" style:parent-style-name="Standard"><style:paragraph-properties fo:text-align="end"/></style:style>` +
    `<style:style style:name="Tbl" style:family="table"><style:table-properties style:width="100%" table:align="margins"/></style:style>` +
    [...tableWidths].map((w) => `<style:style style:name="Tbl${w}" style:family="table"><style:table-properties style:width="${(w / 96).toFixed(3)}in" table:align="left"/></style:style>`).join("") +
    `<text:list-style style:name="L_bul">${[1, 2, 3, 4, 5, 6].map((l) => `<text:list-level-style-bullet text:level="${l}" text:bullet-char="${["•", "◦", "▪"][(l - 1) % 3]}"><style:list-level-properties text:list-level-position-and-space-mode="label-alignment"><style:list-level-label-alignment text:label-followed-by="listtab" fo:text-indent="-0.25in" fo:margin-left="${(l * 0.5).toFixed(2)}in"/></style:list-level-properties></text:list-level-style-bullet>`).join("")}</text:list-style>` +
    ["", ...listTypes].map((type) => `<text:list-style style:name="L_num${type}">${[1, 2, 3, 4, 5, 6].map((l) => `<text:list-level-style-number text:level="${l}" style:num-suffix="." style:num-format="${type || ["1", "a", "i"][(l - 1) % 3]}"><style:list-level-properties text:list-level-position-and-space-mode="label-alignment"><style:list-level-label-alignment text:label-followed-by="listtab" fo:text-indent="-0.25in" fo:margin-left="${(l * 0.5).toFixed(2)}in"/></style:list-level-properties></text:list-level-style-number>`).join("")}</text:list-style>`).join("") +
    [...colStyles].map(([w, name]) => `<style:style style:name="${name}" style:family="table-column"><style:table-column-properties style:column-width="${(w / 96).toFixed(3)}in"/></style:style>`).join("");

  const content = `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${NS}><office:automatic-styles>${auto}</office:automatic-styles><office:body><office:text>${body}</office:text></office:body></office:document-content>`;

  const [pw, ph] = PAGE_SIZES_MM[settings.page.size];
  const land = settings.page.orientation === "landscape";
  const mg = settings.page.margins;
  const hfText = (s: string) =>
    escapeXml(s).replace(/\{PAGE\}/g, '<text:page-number text:select-page="current"/>').replace(/\{PAGES\}/g, "<text:page-count/>");
  const hfPart = (kind: "header" | "footer", first = false) => {
    const l = hfLayout(settings, kind, first);
    if (!l.text && !l.picture && !settings.differentFirst) return "";
    const tag = `style:${kind}${first ? "-first" : ""}`;
    const style = { left: "HFL", center: "HF", right: "HFR" };
    const pic = l.picture ? `<text:p text:style-name="${style[l.picture.align]}">${imageFrame({ attrs: { src: l.picture.src, width: (l.picture.width / 25.4) * 96 } }, true)}</text:p>` : "";
    return `<${tag}>${pic}${l.text || !pic ? `<text:p text:style-name="${style[l.align]}">${hfText(l.text)}</text:p>` : ""}</${tag}>`;
  };
  // OpenDocument puts headers inside the page margin, so the margin is shared between the two.
  const space = (kind: "header" | "footer") => {
    const area = kind === "header" ? mg.top : mg.bottom;
    if (!hfPart(kind)) return { edge: area, height: 0 };
    const l = hfLayout(settings, kind);
    const edge = Math.round((l.picture ? (kind === "header" ? l.picture.top : Math.max(2, area - l.bottom!)) : area * 0.45) * 10) / 10;
    return { edge, height: Math.round((area - edge) * 10) / 10 };
  };
  const room = { header: space("header"), footer: space("footer") };
  const named = (key: StyleKey) => {
    const st = blockStyle(t, key);
    const l = key[0] === "h" ? key[1] : "";
    const name = l ? `Heading_20_${l}" style:display-name="Heading ${l}` : key === "title" ? "Title" : "Subtitle";
    return `<style:style style:name="${name}" style:family="paragraph" style:parent-style-name="Standard" style:next-style-name="Standard"${l ? ` style:default-outline-level="${l}"` : ""}><style:paragraph-properties fo:margin-top="${st.before}pt" fo:margin-bottom="${st.after}pt" fo:line-height="${Math.round(st.line * 100)}%"${l ? ' fo:keep-with-next="always"' : ""}/><style:text-properties fo:font-family="${escapeXml(st.font)}" fo:font-size="${st.size}pt" fo:font-weight="${st.bold ? "bold" : "normal"}" fo:font-style="${st.italic ? "italic" : "normal"}" fo:color="${st.color}"/></style:style>`;
  };

  const styles = `<?xml version="1.0" encoding="UTF-8"?><office:document-styles ${NS}>
<office:styles>
<style:default-style style:family="paragraph"><style:paragraph-properties fo:line-height="${Math.round(t.lineHeight * 100)}%"/><style:text-properties fo:font-family="${escapeXml(t.bodyFont)}" fo:font-size="${t.bodySize}pt" fo:language="en" fo:country="GB"/></style:default-style>
<style:style style:name="Standard" style:family="paragraph"><style:paragraph-properties fo:margin-bottom="${t.spaceAfter ?? DEFAULT_SPACE_AFTER}pt"/></style:style>
${STYLE_KEYS.map(named).join("")}
<style:style style:name="Footnote" style:family="paragraph" style:parent-style-name="Standard"><style:text-properties fo:font-size="10pt"/></style:style>
<style:style style:name="Quotations" style:family="paragraph" style:parent-style-name="Standard"><style:paragraph-properties fo:margin-left="0.5in" fo:margin-right="0.5in"/><style:text-properties fo:font-style="italic" fo:color="#555555"/></style:style>
<style:style style:name="Preformatted_20_Text" style:display-name="Preformatted Text" style:family="paragraph"><style:text-properties fo:font-family="Consolas" fo:font-size="10pt"/></style:style>
<style:style style:name="Table_20_Contents" style:display-name="Table Contents" style:family="paragraph" style:parent-style-name="Standard"/>
<style:style style:name="Table_20_Heading" style:display-name="Table Heading" style:family="paragraph" style:parent-style-name="Standard"><style:text-properties fo:font-weight="bold"/></style:style>
<style:style style:name="Horizontal_20_Line" style:display-name="Horizontal Line" style:family="paragraph"><style:paragraph-properties fo:border-bottom="0.5pt solid #999999" fo:padding="0in"/></style:style>
${[1, 2, 3, 4].map((l) => `<style:style style:name="Contents_${l}" style:family="paragraph" style:parent-style-name="Standard"><style:paragraph-properties fo:margin-left="${((l - 1) * 0.25).toFixed(2)}in"/></style:style>`).join("")}
<style:style style:name="HF" style:family="paragraph"><style:paragraph-properties fo:text-align="center"/><style:text-properties fo:font-size="9pt" fo:color="#666666"/></style:style>
<style:style style:name="HFL" style:family="paragraph" style:parent-style-name="HF"><style:paragraph-properties fo:text-align="start"/></style:style><style:style style:name="HFR" style:family="paragraph" style:parent-style-name="HF"><style:paragraph-properties fo:text-align="end"/></style:style>
<style:style style:name="Formula" style:family="graphic"><style:graphic-properties style:vertical-pos="middle" style:vertical-rel="text"/></style:style>${["left", "right"].map((s) => `<style:style style:name="Wrap${s}" style:family="graphic"><style:graphic-properties style:wrap="${s === "left" ? "right" : "left"}" style:horizontal-pos="${s}" style:horizontal-rel="paragraph" style:vertical-pos="top" style:vertical-rel="paragraph" fo:margin-${s === "left" ? "right" : "left"}="0.15in" fo:margin-bottom="0.06in"/></style:style>`).join("")}
</office:styles>
<office:automatic-styles>
<style:page-layout style:name="PL"><style:page-layout-properties fo:page-width="${land ? ph : pw}mm" fo:page-height="${land ? pw : ph}mm" style:print-orientation="${land ? "landscape" : "portrait"}" fo:margin-top="${room.header.edge}mm" fo:margin-right="${mg.right}mm" fo:margin-bottom="${room.footer.edge}mm" fo:margin-left="${mg.left}mm">${settings.columns > 1 ? `<style:columns fo:column-count="${settings.columns}" fo:column-gap="0.5in"/>` : ""}</style:page-layout-properties>${(["header", "footer"] as const).map((k) => (room[k].height ? `<style:${k}-style><style:header-footer-properties fo:min-height="${room[k].height}mm" fo:margin-${k === "header" ? "bottom" : "top"}="0mm"/></style:${k}-style>` : "")).join("")}</style:page-layout>
</office:automatic-styles>
<office:master-styles><style:master-page style:name="Standard" style:page-layout-name="PL">${hfPart("header")}${settings.differentFirst ? hfPart("header", true) : ""}${hfPart("footer")}${settings.differentFirst ? hfPart("footer", true) : ""}</style:master-page></office:master-styles>
</office:document-styles>`;

  const meta = `<?xml version="1.0" encoding="UTF-8"?><office:document-meta ${NS}><office:meta><meta:generator>A.S.D Wordprocessing</meta:generator><dc:title>${escapeXml(settings.title)}</dc:title><dc:creator>${escapeXml(settings.author)}</dc:creator></office:meta></office:document-meta>`;

  zip.file("content.xml", content);
  zip.file("styles.xml", styles);
  zip.file("meta.xml", meta);
  for (const img of images) zip.file(img.path, img.bytes);
  formulas.forEach((f, i) => zip.file(`Formula${i + 1}/content.xml`, `<?xml version="1.0" encoding="UTF-8"?>${f}`));
  zip.file(
    "META-INF/manifest.xml",
    `<?xml version="1.0" encoding="UTF-8"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">` +
      `<manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.text"/>` +
      `<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>` +
      `<manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/>` +
      `<manifest:file-entry manifest:full-path="meta.xml" manifest:media-type="text/xml"/>` +
      formulas.map((_f, i) => `<manifest:file-entry manifest:full-path="Formula${i + 1}/" manifest:media-type="application/vnd.oasis.opendocument.formula"/><manifest:file-entry manifest:full-path="Formula${i + 1}/content.xml" manifest:media-type="text/xml"/>`).join("") +
      images.map((i) => `<manifest:file-entry manifest:full-path="${i.path}" manifest:media-type="${i.mime}"/>`).join("") +
      `</manifest:manifest>`,
  );
  return zip.generateAsync({ type: "base64", mimeType: "application/vnd.oasis.opendocument.text" });
}
