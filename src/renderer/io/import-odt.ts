// Reads OpenDocument Text (.odt, LibreOffice) files into editor HTML.
import JSZip from "jszip";
import type { ImportResult } from "./importers";
import type { PageSetup } from "../../shared/types";

const TEXT = "urn:oasis:names:tc:opendocument:xmlns:text:1.0";
const STYLE = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
const FO = "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0";
const TABLE = "urn:oasis:names:tc:opendocument:xmlns:table:1.0";
const DRAW = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";
const XLINK = "http://www.w3.org/1999/xlink";

interface Fmt { bold?: boolean; italic?: boolean; underline?: boolean; strike?: boolean; sub?: boolean; sup?: boolean; color?: string; bg?: string; size?: string; font?: string; align?: string; heading?: number; numbered?: boolean }

function esc(s: string) {
  return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

function readStyles(docs: Document[]): Map<string, Fmt> {
  const map = new Map<string, Fmt>();
  for (const doc of docs) {
    for (const st of Array.from(doc.getElementsByTagNameNS(STYLE, "style"))) {
      const name = st.getAttributeNS(STYLE, "name");
      if (!name) continue;
      const parent = st.getAttributeNS(STYLE, "parent-style-name");
      const f: Fmt = { ...(parent ? map.get(parent) : {}) };
      const tp = st.getElementsByTagNameNS(STYLE, "text-properties")[0];
      if (tp) {
        if (tp.getAttributeNS(FO, "font-weight") === "bold") f.bold = true;
        if (tp.getAttributeNS(FO, "font-style") === "italic") f.italic = true;
        const ul = tp.getAttributeNS(STYLE, "text-underline-style");
        if (ul && ul !== "none") f.underline = true;
        const lt = tp.getAttributeNS(STYLE, "text-line-through-style");
        if (lt && lt !== "none") f.strike = true;
        const pos = tp.getAttributeNS(STYLE, "text-position") ?? "";
        if (/^sub|^-/.test(pos)) f.sub = true;
        else if (/^super|^\d/.test(pos) && !/^0/.test(pos)) f.sup = true;
        const color = tp.getAttributeNS(FO, "color");
        if (color && color.toLowerCase() !== "#000000") f.color = color;
        const bg = tp.getAttributeNS(FO, "background-color");
        if (bg && bg !== "transparent") f.bg = bg;
        const size = tp.getAttributeNS(FO, "font-size");
        if (size && /pt$/.test(size)) f.size = size;
        const font = tp.getAttributeNS(FO, "font-family") ?? tp.getAttributeNS(STYLE, "font-name");
        if (font) f.font = font.replace(/'/g, "");
      }
      const pp = st.getElementsByTagNameNS(STYLE, "paragraph-properties")[0];
      const al = pp?.getAttributeNS(FO, "text-align");
      if (al) f.align = al === "start" ? "left" : al === "end" ? "right" : al;
      const m = /^Heading[ _]?(\d)/i.exec(name) ?? /^Heading[ _]?(\d)/i.exec(st.getAttributeNS(STYLE, "display-name") ?? "");
      if (m) f.heading = +m[1];
      else if (/^Title$/i.test(name)) f.heading = 1;
      map.set(name, f);
    }
    for (const ls of Array.from(doc.getElementsByTagNameNS(TEXT, "list-style"))) {
      const name = ls.getAttributeNS(STYLE, "name");
      const first = ls.firstElementChild;
      if (name) map.set(`list:${name}`, { numbered: first?.localName === "list-level-style-number" });
    }
  }
  return map;
}

export async function importOdt(buf: ArrayBuffer): Promise<ImportResult> {
  const zip = await JSZip.loadAsync(buf);
  const contentXml = await zip.file("content.xml")?.async("string");
  if (!contentXml) throw new Error("This doesn't look like an OpenDocument text file.");
  const parser = new DOMParser();
  const content = parser.parseFromString(contentXml, "application/xml");
  const stylesXml = await zip.file("styles.xml")?.async("string");
  const stylesDoc = stylesXml ? parser.parseFromString(stylesXml, "application/xml") : null;
  const styles = readStyles(stylesDoc ? [stylesDoc, content] : [content]);
  const warnings: string[] = [];
  const formulas = new Map<string, string>();
  for (const name of Object.keys(zip.files)) {
    // Equations written by this app carry their original text.
    const m = /^([^/]+)\/content\.xml$/.exec(name);
    const latex = m && parser.parseFromString(await zip.file(name)!.async("string"), "application/xml").getElementsByTagName("annotation")[0];
    if (m && latex?.getAttribute("encoding") === "application/x-tex") formulas.set(m[1], latex.textContent ?? "");
  }
  const wrapStyle = (name: string | null): string => {
    for (const d of [content, stylesDoc])
      for (const s of Array.from(d?.getElementsByTagNameNS(STYLE, "graphic-properties") ?? [])) {
        if ((s.parentNode as Element).getAttributeNS(STYLE, "name") !== name) continue;
        const side = s.getAttributeNS(STYLE, "horizontal-pos");
        if (/^(left|right|parallel|dynamic)$/.test(s.getAttributeNS(STYLE, "wrap") ?? "") && (side === "left" || side === "right")) return side;
      }
    return "";
  };
  const px = (v: string | null) => {
    const n = parseFloat(v ?? "");
    const k = { in: 96, cm: 37.795, mm: 3.7795, pt: 1.3333, px: 1 }[/[a-z]+$/.exec(v ?? "")?.[0] ?? ""];
    return n && k ? Math.round(n * k) : 0;
  };
  const images = new Map<string, string>();
  for (const name of Object.keys(zip.files)) {
    if (/^Pictures\/./.test(name) && !zip.files[name].dir) {
      const ext = name.split(".").pop()!.toLowerCase().replace("jpg", "jpeg");
      images.set(name, `data:image/${ext === "svg" ? "svg+xml" : ext};base64,${await zip.file(name)!.async("base64")}`);
    }
  }

  const css = (f: Fmt) => {
    const parts: string[] = [];
    if (f.color) parts.push(`color:${f.color}`);
    if (f.size) parts.push(`font-size:${f.size}`);
    if (f.font) parts.push(`font-family:${f.font}`);
    return parts.join(";");
  };

  const wrap = (html: string, f: Fmt) => {
    if (!html) return html;
    if (f.bold) html = `<strong>${html}</strong>`;
    if (f.italic) html = `<em>${html}</em>`;
    if (f.underline) html = `<u>${html}</u>`;
    if (f.strike) html = `<s>${html}</s>`;
    if (f.sub) html = `<sub>${html}</sub>`;
    if (f.sup) html = `<sup>${html}</sup>`;
    if (f.bg) html = `<mark data-color="${esc(f.bg)}" style="background-color:${esc(f.bg)}">${html}</mark>`;
    const style = css(f);
    if (style) html = `<span style="${esc(style)}">${html}</span>`;
    return html;
  };

  const inline = (node: Node): string => {
    if (node.nodeType === Node.TEXT_NODE) return esc(node.textContent ?? "");
    if (node.nodeType !== Node.ELEMENT_NODE) return "";
    const el = node as Element;
    const kids = () => Array.from(el.childNodes).map(inline).join("");
    if (el.namespaceURI === TEXT) {
      switch (el.localName) {
        case "span": return wrap(kids(), styles.get(el.getAttributeNS(TEXT, "style-name") ?? "") ?? {});
        case "a": return `<a href="${esc(el.getAttributeNS(XLINK, "href") ?? "")}">${kids()}</a>`;
        case "line-break": return "<br>";
        case "tab": return "\t";
        case "s": return " ".repeat(Math.max(1, parseInt(el.getAttributeNS(TEXT, "c") ?? "1", 10)));
        case "note": {
          const body = el.getElementsByTagNameNS(TEXT, "note-body")[0];
          return body ? `<sup data-footnote="${esc((body.textContent ?? "").trim())}"></sup>` : "";
        }
        case "bookmark": case "bookmark-start": case "bookmark-end": case "soft-page-break": return "";
        default: return kids();
      }
    }
    if (el.namespaceURI === DRAW) {
      if (el.localName === "image") {
        const src = images.get(el.getAttributeNS(XLINK, "href") ?? "");
        return src ? `<img src="${src}">` : "";
      }
      if (el.localName === "frame") {
        const img = el.getElementsByTagNameNS(DRAW, "image")[0];
        const object = el.getElementsByTagNameNS(DRAW, "object")[0]?.getAttributeNS(XLINK, "href")?.replace(/^\.\//, "").replace(/\/$/, "");
        const latex = object ? formulas.get(object) : undefined;
        if (latex) return `<span data-equation="${esc(latex)}"></span>`;
        if (!img) return "";
        const SVG = "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0";
        const w = px(el.getAttributeNS(SVG, "width")), h = px(el.getAttributeNS(SVG, "height"));
        const side = wrapStyle(el.getAttributeNS(DRAW, "style-name"));
        return inline(img).replace(/>$/, `${w && h ? ` width="${w}" height="${h}"` : ""}${side ? ` data-wrap="${side}"` : ""}>`);
      }
      return "";
    }
    return kids();
  };

  const para = (el: Element, forceHeading?: number): string => {
    const f = styles.get(el.getAttributeNS(TEXT, "style-name") ?? "") ?? {};
    const level = forceHeading ?? f.heading;
    // Headings take their look from the document's theme; ordinary paragraphs keep
    // bold, italic, underline and colour set on the whole paragraph.
    const inner = Array.from(el.childNodes).map(inline).join("");
    const body = level ? inner : wrap(inner, { bold: f.bold, italic: f.italic, underline: f.underline, strike: f.strike, color: f.color });
    const align = f.align && f.align !== "left" ? ` style="text-align:${f.align}"` : "";
    if (level) return `<h${Math.min(6, level)}${align}>${body}</h${Math.min(6, level)}>`;
    return `<p${align}>${body}</p>`;
  };

  const blocks = (parent: Element): string =>
    Array.from(parent.children).map((el) => {
      if (el.namespaceURI === TEXT) {
        switch (el.localName) {
          case "p": return para(el);
          case "h": return para(el, parseInt(el.getAttributeNS(TEXT, "outline-level") ?? "1", 10) || 1);
          case "list": {
            const ls = styles.get(`list:${el.getAttributeNS(TEXT, "style-name") ?? ""}`);
            const tag = ls?.numbered ? "ol" : "ul";
            const items = Array.from(el.children).filter((c) => c.localName === "list-item" || c.localName === "list-header");
            return `<${tag}>${items.map((li) => `<li>${blocks(li) || "<p></p>"}</li>`).join("")}</${tag}>`;
          }
          case "section": case "index-body": return blocks(el);
          case "table-of-content": {
            const body = el.getElementsByTagNameNS(TEXT, "index-body")[0];
            return body ? blocks(body) : "";
          }
          default: return "";
        }
      }
      if (el.namespaceURI === TABLE && el.localName === "table") {
        const rows = Array.from(el.getElementsByTagNameNS(TABLE, "table-row"));
        return `<table><tbody>${rows.map((r) => `<tr>${Array.from(r.children).filter((c) => c.localName === "table-cell").map((c) => {
          const span = parseInt(c.getAttributeNS(TABLE, "number-columns-spanned") ?? "1", 10);
          return `<td${span > 1 ? ` colspan="${span}"` : ""}>${blocks(c) || "<p></p>"}</td>`;
        }).join("")}</tr>`).join("")}</tbody></table>`;
      }
      return "";
    }).join("");

  const office = content.getElementsByTagNameNS(TEXT, "p")[0]?.ownerDocument ?? content;
  const textRoot = office.getElementsByTagNameNS("urn:oasis:names:tc:opendocument:xmlns:office:1.0", "text")[0];
  if (!textRoot) throw new Error("This OpenDocument file has no text.");
  const html = blocks(textRoot);

  // Page size and margins from the page layout.
  let page: Partial<PageSetup> | undefined;
  const pl = stylesDoc?.getElementsByTagNameNS(STYLE, "page-layout-properties")[0];
  if (pl) {
    const mm = (v: string | null) => {
      if (!v) return undefined;
      const n = parseFloat(v);
      if (/cm$/.test(v)) return Math.round(n * 100) / 10;
      if (/mm$/.test(v)) return n;
      if (/in$/.test(v)) return Math.round(n * 254) / 10;
      if (/pt$/.test(v)) return Math.round((n / 72) * 254) / 10;
      return undefined;
    };
    const w = mm(pl.getAttributeNS(FO, "page-width"));
    const h = mm(pl.getAttributeNS(FO, "page-height"));
    if (w && h) {
      const landscape = w > h;
      const sw = Math.min(w, h);
      const sh = Math.max(w, h);
      const size: PageSetup["size"] = Math.abs(sw - 215.9) < 3 ? (Math.abs(sh - 355.6) < 3 ? "Legal" : "Letter") : Math.abs(sw - 148) < 3 ? "A5" : "A4";
      page = { size, orientation: landscape ? "landscape" : "portrait" };
    }
    const top = mm(pl.getAttributeNS(FO, "margin-top"));
    const right = mm(pl.getAttributeNS(FO, "margin-right"));
    const bottom = mm(pl.getAttributeNS(FO, "margin-bottom"));
    const left = mm(pl.getAttributeNS(FO, "margin-left"));
    // Headers and footers take their space from inside the margin.
    const room = (kind: string) => {
      const hf = (pl.parentNode as Element).getElementsByTagNameNS(STYLE, `${kind}-style`)[0]?.getElementsByTagNameNS(STYLE, "header-footer-properties")[0];
      return hf ? (mm(hf.getAttributeNS(FO, "min-height")) ?? 0) + (mm(hf.getAttributeNS(FO, kind === "header" ? "margin-bottom" : "margin-top")) ?? 0) : 0;
    };
    if (top !== undefined && right !== undefined && bottom !== undefined && left !== undefined) page = { ...(page ?? {}), margins: { top: Math.round((top + room("header")) * 10) / 10, right, bottom: Math.round((bottom + room("footer")) * 10) / 10, left } };
  }
  // Saving over the original would lose what isn't read above.
  return { html: html || "<p></p>", warnings, page, lost: ["some OpenDocument formatting (such as headers, spacing and table styles)"] };
}
