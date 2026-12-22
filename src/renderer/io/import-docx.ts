// Reads Word documents (.docx) into editor HTML, keeping fonts, sizes, colours, paragraph
// layout, lists, tables, pictures, comments, tracked changes, footnotes and page setup.
//
// Formatting is worked out the way Word does it (document defaults, then styles, then direct
// formatting) and only written into the HTML where it differs from the document's own style.
import JSZip from "jszip";
import type { ImportResult } from "./importers";
import type { PageSetup } from "../../shared/types";
import { blockStyle, DEFAULT_SPACE_AFTER, LIST_SPACE_AFTER, PAGE_SIZES_MM, STYLE_KEYS, type BlockStyle, type DocSettings, type DocTheme, type HfPicture, type Side, type StyleKey } from "../doc/model";
import { ommlToLatex } from "../doc/math";
import { readChart, readShape } from "./docx-objects";
import { OWN } from "./docx-parts";
import { escapeXml as esc } from "./style-utils";

// ---------- XML helpers (namespace prefixes are always the standard ones in Word files) ----------

const kids = (e: Element | null | undefined): Element[] => {
  const out: Element[] = [];
  for (let n = e?.firstChild ?? null; n; n = n.nextSibling) if (n.nodeType === 1) out.push(n as Element);
  return out;
};
const kid = (e: Element | null | undefined, name: string) => kids(e).find((k) => k.nodeName === name);
const all = (e: Element | Document | null | undefined, name: string): Element[] => (e ? Array.from(e.getElementsByTagName(name)) : []);
const val = (e: Element | null | undefined, name = "w:val") => (e?.hasAttribute(name) ? e.getAttribute(name)! : undefined);
const num = (v: string | undefined) => (v === undefined || v === "" || !isFinite(+v) ? undefined : +v);
/** On/off elements such as <w:b/>: missing is undefined, w:val="0" is false. */
const toggle = (e: Element | undefined) => (e ? !/^(0|false|off|none)$/i.test(val(e) ?? "1") : undefined);
const round = (n: number) => Math.round(n * 100) / 100;

// ---------- properties ----------

interface Run {
  font?: string;
  size?: number;
  color?: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  vert?: "sub" | "sup";
  highlight?: string;
  caps?: "all" | "small";
  hidden?: boolean;
}
interface Para {
  align?: string;
  left?: number;
  right?: number;
  first?: number;
  before?: number;
  after?: number;
  line?: string;
  contextual?: boolean;
  breakBefore?: boolean;
  numId?: string;
  ilvl?: number;
  shade?: string;
  bottomBorder?: string;
  boxed?: boolean;
}
interface Style {
  id: string;
  name: string;
  type: string;
  basedOn?: string;
  run: Run;
  para: Para;
  el: Element;
}
interface Level {
  fmt: string;
  text: string;
  start: number;
  para: Para;
}

const HIGHLIGHT: Record<string, string> = {
  yellow: "#ffff00", green: "#00ff00", cyan: "#00ffff", magenta: "#ff00ff", blue: "#0000ff", red: "#ff0000", darkBlue: "#000080",
  darkCyan: "#008080", darkGreen: "#008000", darkMagenta: "#800080", darkRed: "#800000", darkYellow: "#808000", darkGray: "#808080",
  lightGray: "#c0c0c0", black: "#000000", white: "#ffffff",
};

const merge = <T extends object>(a: T, b: Partial<T>): T => {
  const out = { ...a };
  for (const k of Object.keys(b) as (keyof T)[]) if (b[k] !== undefined) out[k] = b[k] as T[keyof T];
  return out;
};

const hexFill = (e: Element | undefined) => {
  const f = val(e, "w:fill");
  return f && /^[0-9a-f]{6}$/i.test(f) ? `#${f.toLowerCase()}` : undefined;
};

class DocxReader {
  private rels = new Map<string, { target: string; external: boolean }>();
  private styles = new Map<string, Style>();
  private defaultPara: Para = {};
  private defaultRun: Run = {};
  private levels = new Map<string, Level[]>();
  private abstractOf = new Map<string, string>();
  private counters = new Map<string, number[]>();
  private images = new Map<string, string>();
  private comments = new Map<string, { author: string; date: string; text: string }>();
  private notes = new Map<string, string>();
  private themeFonts: Record<string, string> = {};
  private themeColors: Record<string, string> = {};
  private charts = new Map<string, Document>();
  /** How wide the text is, in pixels, to tell which side a picture is on. */
  private textWidth = 600;
  private theme!: DocTheme;
  private bodyStyleId = "";
  private openComments = new Set<string>();
  /** Things this app can't hold, in plain words. */
  private lost = new Set<string>();
  /** Field codes being read: { instr, inResult }. */
  private fields: { instr: string; result: boolean }[] = [];
  private tocDepth = -1;
  private floats: string[] = [];
  private tocWritten = false;

  constructor(private zip: JSZip) {}

  private async xml(path: string): Promise<Document | null> {
    const t = await this.zip.file(path)?.async("string");
    return t ? new DOMParser().parseFromString(t.replace(/^\uFEFF/, ""), "text/xml") : null;
  }

  private async readRels(path: string) {
    const map = new Map<string, { target: string; external: boolean }>();
    for (const r of all(await this.xml(path), "Relationship"))
      map.set(r.getAttribute("Id")!, { target: r.getAttribute("Target") ?? "", external: r.getAttribute("TargetMode") === "External" });
    return map;
  }

  private partPath(target: string) {
    if (target.startsWith("/")) return target.slice(1);
    const parts = `word/${target}`.split("/");
    const out: string[] = [];
    for (const p of parts) p === ".." ? out.pop() : p !== "." && out.push(p);
    return out.join("/");
  }

  // ---------- reading properties ----------

  private runProps(r: Element | undefined): Run {
    if (!r) return {};
    const out: Run = {};
    for (const p of kids(r)) {
      switch (p.nodeName) {
        case "w:rFonts": {
          const th = val(p, "w:asciiTheme") ?? val(p, "w:hAnsiTheme");
          out.font = (th && this.themeFonts[th.startsWith("major") ? "major" : "minor"]) || val(p, "w:ascii") || val(p, "w:hAnsi") || undefined;
          break;
        }
        case "w:sz": { const s = num(val(p)); if (s) out.size = s / 2; break; }
        case "w:color": { const c = val(p); if (c) out.color = /^[0-9a-f]{6}$/i.test(c) ? `#${c.toLowerCase()}` : "auto"; break; }
        case "w:b": out.bold = toggle(p); break;
        case "w:i": out.italic = toggle(p); break;
        case "w:u": out.underline = toggle(p); break;
        case "w:strike": case "w:dstrike": out.strike = toggle(p) || out.strike; break;
        case "w:vertAlign": { const v = val(p); out.vert = v === "subscript" ? "sub" : v === "superscript" ? "sup" : undefined; break; }
        case "w:highlight": out.highlight = HIGHLIGHT[val(p) ?? ""] ?? (val(p) === "none" ? "" : undefined); break;
        case "w:shd": { const f = hexFill(p); if (f && f !== "#ffffff" && !out.highlight) out.highlight = f; break; }
        case "w:caps": if (toggle(p)) out.caps = "all"; break;
        case "w:smallCaps": if (toggle(p)) out.caps = "small"; break;
        case "w:vanish": out.hidden = toggle(p); break;
      }
    }
    return out;
  }

  private paraProps(p: Element | undefined): Para {
    if (!p) return {};
    const out: Para = {};
    const pt = (v: string | undefined) => { const n = num(v); return n === undefined ? undefined : n / 20; };
    for (const c of kids(p)) {
      switch (c.nodeName) {
        case "w:jc": {
          const v = val(c);
          out.align = v === "center" ? "center" : v === "right" || v === "end" ? "right" : v === "both" || v === "distribute" ? "justify" : "left";
          break;
        }
        case "w:ind": {
          out.left = pt(val(c, "w:left") ?? val(c, "w:start"));
          out.right = pt(val(c, "w:right") ?? val(c, "w:end"));
          const hang = pt(val(c, "w:hanging"));
          out.first = hang ? -hang : pt(val(c, "w:firstLine"));
          break;
        }
        case "w:spacing": {
          if (val(c, "w:beforeAutospacing") === "1") out.before = 14;
          else out.before = pt(val(c, "w:before"));
          if (val(c, "w:afterAutospacing") === "1") out.after = 14;
          else out.after = pt(val(c, "w:after"));
          const line = num(val(c, "w:line"));
          if (line) out.line = /exact|atLeast/.test(val(c, "w:lineRule") ?? "auto") ? `${round(line / 20)}pt` : String(round(line / 240));
          break;
        }
        case "w:contextualSpacing": out.contextual = toggle(c); break;
        case "w:pageBreakBefore": out.breakBefore = toggle(c); break;
        case "w:numPr":
          out.numId = val(kid(c, "w:numId"));
          out.ilvl = num(val(kid(c, "w:ilvl")));
          break;
        case "w:shd": { const f = hexFill(c); if (f && f !== "#ffffff") out.shade = f; break; }
        case "w:pBdr": {
          const on = (n: string) => { const b = kid(c, n); return !!b && !/^(nil|none)$/.test(val(b) ?? "none"); };
          const c0 = val(kid(c, "w:bottom"), "w:color");
          out.bottomBorder = on("w:bottom") ? (c0 && /^[0-9a-f]{6}$/i.test(c0) ? `#${c0.toLowerCase()}` : "#000000") : "";
          out.boxed = on("w:top") || on("w:left") || on("w:right");
          break;
        }
      }
    }
    return out;
  }

  private chain(id: string | undefined): Style[] {
    const out: Style[] = [];
    for (let s = id ? this.styles.get(id) : undefined; s && !out.includes(s); s = s.basedOn ? this.styles.get(s.basedOn) : undefined) out.unshift(s);
    return out;
  }
  private styleRun = (id: string | undefined, base: Run): Run => this.chain(id).reduce((a, s) => merge(a, s.run), base);
  private stylePara = (id: string | undefined, base: Para): Para => this.chain(id).reduce((a, s) => merge(a, s.para), base);

  /** Which of the app's own styles a Word paragraph style corresponds to. */
  private styleKey(id: string | undefined): StyleKey | "quote" | "toc" | "tocHeading" | null {
    for (const s of this.chain(id).reverse()) {
      const n = s.name.toLowerCase();
      const m = /^heading (\d)$/.exec(n);
      if (m) return `h${Math.min(6, +m[1])}` as StyleKey;
      if (n === "title" || n === "subtitle") return n;
      if (n === "quote" || n === "intense quote") return "quote";
      if (/^toc \d$/.test(n)) return "toc";
      if (n === "toc heading") return "tocHeading";
    }
    return null;
  }

  // ---------- parts ----------

  private async readStyles() {
    const th = await this.xml("word/theme/theme1.xml");
    for (const k of ["major", "minor"]) {
      const face = val(kid(all(th, `a:${k}Font`)[0], "a:latin"), "typeface");
      if (face && !face.startsWith("+")) this.themeFonts[k] = face;
    }
    for (const c of kids(all(th, "a:clrScheme")[0])) {
      const v = val(kid(c, "a:srgbClr"), "val") ?? val(kid(c, "a:sysClr"), "lastClr");
      if (v) this.themeColors[c.nodeName.slice(2)] = `#${v.toLowerCase()}`;
    }
    const doc = await this.xml("word/styles.xml");
    const def = all(doc, "w:docDefaults")[0];
    this.defaultRun = merge({ font: "Times New Roman", size: 10 } as Run, this.runProps(kid(kid(def, "w:rPrDefault"), "w:rPr")));
    this.defaultPara = this.paraProps(kid(kid(def, "w:pPrDefault"), "w:pPr"));
    for (const el of all(doc, "w:style")) {
      const id = val(el, "w:styleId") ?? "";
      const type = val(el, "w:type") ?? "paragraph";
      this.styles.set(id, {
        id, type, el,
        name: val(kid(el, "w:name")) ?? id,
        basedOn: val(kid(el, "w:basedOn")),
        run: this.runProps(kid(el, "w:rPr")),
        para: this.paraProps(kid(el, "w:pPr")),
      });
      if (type === "paragraph" && val(el, "w:default") === "1") this.bodyStyleId = id;
    }

    const body = this.styleRun(this.bodyStyleId, this.defaultRun);
    const bodyP = this.stylePara(this.bodyStyleId, this.defaultPara);
    const byName = (n: string) => [...this.styles.values()].find((s) => s.type === "paragraph" && s.name.toLowerCase() === n);
    const color = (c: string | undefined) => (!c || c === "auto" ? "#000000" : c);
    const multiple = (l: string | undefined) => (l && !/pt$/.test(l) ? +l : 1);
    this.theme = {
      id: "document", name: "This document",
      bodyFont: body.font!, bodySize: body.size!, headingFont: body.font!, headingColor: "#000000",
      lineHeight: multiple(bodyP.line), spaceAfter: bodyP.after ?? 0, styles: {},
    };
    for (const key of STYLE_KEYS) {
      const s = byName(key[0] === "h" ? `heading ${key[1]}` : key);
      if (!s) continue;
      const r = this.styleRun(s.id, this.defaultRun);
      const p = this.stylePara(s.id, this.defaultPara);
      const b: BlockStyle = {
        font: r.font!, size: r.size!, color: color(r.color), bold: !!r.bold, italic: !!r.italic,
        before: p.before ?? 0, after: p.after ?? 0, line: multiple(p.line),
      };
      this.theme.styles![key] = b;
      if (key === "h1") {
        this.theme.headingFont = b.font;
        this.theme.headingColor = b.color;
      }
    }
  }

  private async readNumbering() {
    const doc = await this.xml("word/numbering.xml");
    if (!doc) return;
    const level = (l: Element): Level => ({
      fmt: val(kid(l, "w:numFmt")) ?? "decimal",
      text: val(kid(l, "w:lvlText")) ?? "",
      start: num(val(kid(l, "w:start"))) ?? 1,
      para: this.paraProps(kid(l, "w:pPr")),
    });
    const abs = new Map<string, Level[]>();
    for (const a of all(doc, "w:abstractNum")) {
      const ls: Level[] = [];
      for (const l of kids(a).filter((k) => k.nodeName === "w:lvl")) ls[+(val(l, "w:ilvl") ?? 0)] = level(l);
      abs.set(val(a, "w:abstractNumId") ?? "", ls);
    }
    for (const n of kids(doc.documentElement).filter((k) => k.nodeName === "w:num")) {
      const id = val(n, "w:numId") ?? "";
      const a = val(kid(n, "w:abstractNumId")) ?? "";
      const ls = [...(abs.get(a) ?? [])];
      let own = false;
      for (const o of kids(n).filter((k) => k.nodeName === "w:lvlOverride")) {
        const i = +(val(o, "w:ilvl") ?? 0);
        const l = kid(o, "w:lvl");
        const st = num(val(kid(o, "w:startOverride")));
        if (l) ls[i] = level(l);
        if (st !== undefined && ls[i]) { ls[i] = { ...ls[i], start: st }; own = true; }
      }
      this.levels.set(id, ls);
      this.abstractOf.set(id, own ? `n${id}` : `a${a}`);
    }
  }

  private plain(e: Element): string {
    return kids(e).filter((k) => k.nodeName === "w:p").map((p) => {
      let t = "";
      const walk = (x: Element) => {
        for (const c of kids(x)) {
          if (c.nodeName === "w:t") t += c.textContent ?? "";
          else if (c.nodeName === "w:tab") t += "\t";
          else if (c.nodeName === "w:br") t += "\n";
          else if (!/^w:(pPr|rPr|del|instrText)$/.test(c.nodeName)) walk(c);
        }
      };
      walk(p);
      return t;
    }).join("\n").trim();
  }

  private async readNotes() {
    const replies: { parent: string; id: string }[] = [];
    const cdoc = await this.xml("word/comments.xml");
    const paraToId = new Map<string, string>();
    for (const c of all(cdoc, "w:comment")) {
      const id = val(c, "w:id") ?? "";
      this.comments.set(id, { author: val(c, "w:author") ?? "", date: val(c, "w:date") ?? "", text: this.plain(c) });
      for (const p of all(c, "w:p")) if (val(p, "w14:paraId")) paraToId.set(val(p, "w14:paraId")!, id);
    }
    for (const x of all(await this.xml("word/commentsExtended.xml"), "w15:commentEx")) {
      const id = paraToId.get(val(x, "w15:paraId") ?? "");
      const parent = paraToId.get(val(x, "w15:paraIdParent") ?? "");
      if (id && parent) replies.push({ id, parent });
    }
    // Replies are kept inside the comment they answer.
    for (const { id, parent } of replies) {
      const r = this.comments.get(id), p = this.comments.get(parent);
      if (!r || !p) continue;
      p.text += `\n${r.author || "Reply"}: ${r.text}`;
      this.comments.delete(id);
    }
    for (const [part, tag] of [["footnotes", "w:footnote"], ["endnotes", "w:endnote"]] as const)
      for (const n of all(await this.xml(`word/${part}.xml`), tag))
        if (!val(n, "w:type") || val(n, "w:type") === "normal") this.notes.set(`${tag}:${val(n, "w:id")}`, this.plain(n).replace(/\s*\n\s*/g, " "));
  }

  private async readImages(rels = this.rels): Promise<Map<string, string>> {
    const images = new Map<string, string>();
    const mime: Record<string, string> = { png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", bmp: "image/bmp", webp: "image/webp", svg: "image/svg+xml" };
    for (const [id, r] of rels) {
      const ext = /\.(\w+)$/.exec(r.target)?.[1].toLowerCase() ?? "";
      if (r.external || !mime[ext]) continue;
      const data = await this.zip.file(this.partPath(r.target))?.async("base64");
      if (data) images.set(id, `data:${mime[ext]};base64,${data}`);
    }
    return images;
  }

  // ---------- inline content ----------

  /** Wraps text in the marks that differ from how the block already looks. */
  private span(text: string, r: Run, base: Run): string {
    if (!text) return "";
    let h = text;
    const css: string[] = [];
    if (r.font && r.font !== base.font) css.push(`font-family: ${/\s/.test(r.font) ? `&quot;${esc(r.font)}&quot;` : esc(r.font)}`);
    if (r.size && r.size !== base.size && !r.vert) css.push(`font-size: ${r.size}pt`);
    const col = (c: string | undefined) => (!c || c === "auto" ? "#000000" : c);
    if (col(r.color) !== col(base.color)) css.push(`color: ${col(r.color)}`);
    if (css.length) h = `<span style="${css.join("; ")}">${h}</span>`;
    if (r.caps && r.caps !== base.caps) h = `<span data-caps="${r.caps}">${h}</span>`;
    if (r.bold && !base.bold) h = `<strong>${h}</strong>`;
    if (r.italic && !base.italic) h = `<em>${h}</em>`;
    if (r.underline && !base.underline) h = `<u>${h}</u>`;
    if (r.strike) h = `<s>${h}</s>`;
    if (r.vert) h = `<${r.vert}>${h}</${r.vert}>`;
    if (r.highlight) h = `<mark data-color="${r.highlight}" style="background-color: ${r.highlight}">${h}</mark>`;
    return h;
  }

  private review(h: string, change: string): string {
    if (!h) return h;
    for (const id of this.openComments) {
      const c = this.comments.get(id);
      if (c) h = `<span data-comment-id="w${esc(id)}" data-author="${esc(c.author)}" data-date="${esc(c.date)}" data-text="${esc(c.text).replace(/\n/g, "&#10;")}">${h}</span>`;
    }
    return change ? `<${change}>${h}</${change.split(" ")[0]}>` : h;
  }

  /**
   * Reads a paragraph's content. Pictures, page breaks and text boxes can't sit inside a line
   * here, so they come back as separate pieces between runs of text.
   */
  private inline(p: Element, base: Run, para: Run): { html: string; block: boolean }[] {
    const pieces: { html: string; block: boolean }[] = [];
    let cur = "";
    const block = (html: string) => {
      if (cur) pieces.push({ html: cur, block: false });
      cur = "";
      pieces.push({ html, block: true });
    };
    const add = (h: string, change: string, link: string) => {
      const x = this.review(h, change);
      cur += link && x ? `<a href="${esc(link)}">${x}</a>` : x;
    };

    const fieldLink = () => {
      for (const f of this.fields) {
        const m = /HYPERLINK\s+"([^"]+)"/.exec(f.instr);
        if (m && f.result && /^(https?|mailto):/i.test(m[1])) return m[1];
      }
      return "";
    };

    const run = (r: Element, change: string, link: string) => {
      const pr = kid(r, "w:rPr");
      const props = merge(this.styleRun(val(kid(pr, "w:rStyle")), para), this.runProps(pr));
      if (link) {
        // The app draws links itself, so the Hyperlink style isn't repeated.
        props.underline = false;
        props.color = base.color;
      }
      let text = "";
      const flush = () => {
        const inCode = this.fields.some((f) => !f.result);
        if (text && !props.hidden && !inCode) add(this.span(text, props, base), change, link || fieldLink());
        text = "";
      };
      const walk = (x: Element) => {
        for (const c of kids(x)) {
          switch (c.nodeName) {
            case "w:t": case "w:delText": text += esc(c.textContent ?? ""); break;
            case "w:tab": text += "\t"; break;
            case "w:noBreakHyphen": text += "\u2011"; break;
            case "w:softHyphen": text += "\u00ad"; break;
            case "w:sym": {
              const code = parseInt(val(c, "w:char") ?? "", 16);
              if (code) {
                flush();
                add(this.span(esc(String.fromCodePoint(code)), { ...props, font: val(c, "w:font") ?? props.font }, base), change, link);
              }
              break;
            }
            case "w:br":
              if (val(c, "w:type") === "page") { flush(); block('<div data-page-break=""></div>'); }
              else if (val(c, "w:type") === "column") this.lost.add("column breaks");
              else { flush(); cur += "<br>"; }
              break;
            case "w:cr": flush(); cur += "<br>"; break;
            case "w:footnoteReference": case "w:endnoteReference": {
              flush();
              const kind = c.nodeName === "w:footnoteReference" ? "w:footnote" : "w:endnote";
              const t = this.notes.get(`${kind}:${val(c, "w:id")}`);
              if (kind === "w:endnote" && t !== undefined) this.lost.add("endnotes (kept as footnotes)");
              if (t !== undefined) add(`<sup data-footnote="${esc(t)}"></sup>`, change, "");
              break;
            }
            case "w:fldChar": {
              flush();
              const t = val(c, "w:fldCharType");
              if (t === "begin") this.fields.push({ instr: "", result: false });
              else if (t === "separate" && this.fields.length) {
                const f = this.fields[this.fields.length - 1];
                f.result = true;
                if (/^\s*TOC\b/.test(f.instr) && this.tocDepth < 0) this.tocDepth = this.fields.length;
                const mf = /^\s*MERGEFIELD\s+"?([^"\\]+?)"?\s*(\\|$)/.exec(f.instr);
                if (mf) add(this.span(esc(`{{${mf[1].trim()}}}`), props, base), change, link);
                if (mf) props.hidden = true;
              } else if (t === "end") {
                if (this.tocDepth === this.fields.length) this.tocDepth = -2;
                this.fields.pop();
              }
              break;
            }
            case "w:instrText": if (this.fields.length) this.fields[this.fields.length - 1].instr += c.textContent ?? ""; break;
            case "w:drawing": case "w:pict": case "w:object": flush(); this.drawing(c, block); break;
            case "mc:AlternateContent": {
              const choice = kid(c, "mc:Choice");
              walk(choice && all(choice, "w:drawing").length ? choice : kid(c, "mc:Fallback") ?? c);
              break;
            }
          }
        }
      };
      // The shown name of a merge field («Name») is replaced by the {{Name}} form used here.
      if (this.fields.some((f) => f.result && /^\s*MERGEFIELD\b/.test(f.instr))) props.hidden = true;
      walk(r);
      flush();
    };

    const walk = (e: Element, change: string, link: string) => {
      for (const c of kids(e)) {
        switch (c.nodeName) {
          case "w:r": run(c, change, link); break;
          case "w:hyperlink": {
            const r = this.rels.get(val(c, "r:id") ?? "");
            walk(c, change, r?.external && /^(https?|mailto):/i.test(r.target) ? r.target : "");
            break;
          }
          case "w:ins": case "w:moveTo": case "w:del": case "w:moveFrom": {
            const tag = /ins|moveTo/.test(c.nodeName) ? "ins" : "del";
            walk(c, `${tag} data-author="${esc(val(c, "w:author") ?? "")}" data-date="${esc(val(c, "w:date") ?? "")}"`, link);
            break;
          }
          case "w:commentRangeStart": this.openComments.add(val(c, "w:id") ?? ""); break;
          case "w:commentRangeEnd": this.openComments.delete(val(c, "w:id") ?? ""); break;
          case "w:fldSimple": {
            const mf = /^\s*MERGEFIELD\s+"?([^"\\]+?)"?\s*(\\|$)/.exec(val(c, "w:instr") ?? "");
            if (mf) add(this.span(esc(`{{${mf[1].trim()}}}`), merge(para, this.runProps(all(c, "w:rPr")[0])), base), change, link);
            else walk(c, change, link);
            break;
          }
          case "w:sdt": walk(kid(c, "w:sdtContent") ?? c, change, link); break;
          case "w:smartTag": case "w:customXml": case "w:dir": case "w:bdo": walk(c, change, link); break;
          case "m:oMath": case "m:oMathPara":
            for (const m of c.nodeName === "m:oMath" ? [c] : kids(c).filter((k) => k.nodeName === "m:oMath")) {
              const latex = ommlToLatex(m);
              if (latex) add(`<span data-equation="${esc(latex)}"${c.nodeName === "m:oMathPara" ? ' data-display=""' : ""}></span>`, change, "");
            }
            break;
        }
      }
    };
    walk(p, "", "");
    if (cur) pieces.push({ html: cur, block: false });
    return pieces;
  }

  /** Where a drawing sits: round which side the text flows, or how it's aligned when it's on a line of its own. */
  private placement(d: Element, width: number): { wrap?: "left" | "right"; align?: Side } {
    const a = all(d, "wp:anchor")[0];
    if (!a) return {};
    const h = kid(a, "wp:positionH"), v = kid(a, "wp:positionV");
    const named = kid(h, "wp:align")?.textContent?.trim();
    const offset = (Number(kid(h, "wp:posOffset")?.textContent ?? 0) || 0) / 9525;
    const middle = (offset + width / 2) / this.textWidth;
    const side: Side = named ? (/right|outside/.test(named) ? "right" : named === "center" ? "center" : "left") : middle > 0.6 ? "right" : middle < 0.4 ? "left" : "center";
    const wraps = ["wp:wrapSquare", "wp:wrapTight", "wp:wrapThrough"].some((n) => kid(a, n));
    const settled = !!named && val(v, "relativeFrom") === "paragraph" && !Number(kid(v, "wp:posOffset")?.textContent ?? 0);
    if (!settled || (wraps && side === "center") || !(wraps || kid(a, "wp:wrapTopAndBottom"))) this.lost.add("the exact position of floating pictures and shapes");
    return wraps && side !== "center" && width < this.textWidth * 0.85 ? { wrap: side } : { align: side };
  }

  private drawing(d: Element, block: (h: string) => void) {
    const ext = all(d, "wp:extent")[0];
    const w = (num(val(ext, "cx")) ?? 0) / 9525;
    const h = (num(val(ext, "cy")) ?? 0) / 9525;
    const pr = all(d, "wp:docPr")[0];
    const alt = val(pr, "descr") ?? "";
    const own = (val(pr, "name") ?? "").startsWith(`${OWN} `);
    const at = this.placement(d, w);
    /** Adds an <img>, either floating or on its own line. */
    const place = (attrs: string, width: number, height: number) => {
      const img = `<img ${attrs}${width && height ? ` width="${Math.round(width)}" height="${Math.round(height)}"` : ""}`;
      if (at.wrap) this.floats.push(`${img} data-wrap="${at.wrap}">`);
      else block(`${img}${at.align ? (at.align === "left" ? "" : ` data-align="${at.align}"`) : "@ALIGN@"}>`);
    };

    const shapes = all(d, "wps:wsp");
    const box = all(d, "w:txbxContent")[0];
    if (shapes.length === 1 && !(box && (all(box, "w:tbl").length || all(box, "w:drawing").length || all(box, "w:pict").length || (box.textContent ?? "").length > 400))) {
      const s = readShape(shapes[0], this.themeColors, box ? this.plain(box).split("\n") : []);
      if (s) {
        if (!s.exact) this.lost.add("some shape styling (effects, rotation or mixed text formatting)");
        const height = s.callout ? h * 1.125 : Math.max(h, 12);
        place(`data-shape="${esc(JSON.stringify(s.data))}" alt="${esc(alt)}"`, w, height);
        return;
      }
    }
    if (box) {
      this.lost.add("text boxes (their text is kept)");
      block(this.blocks(kids(box), {}));
      return;
    }

    const chart = all(d, "c:chart")[0];
    if (chart) {
      const part = this.charts.get(val(chart, "r:id") ?? "");
      const c = part && readChart(part, this.themeColors);
      if (!c) this.lost.add("charts of a kind this app can't draw");
      else {
        if (!c.exact) this.lost.add("some chart types (shown as the nearest simple chart)");
        else if (!own) this.lost.add("some chart styling (the data, colours and titles are kept)");
        place(`data-chart="${esc(JSON.stringify(c.data))}" alt="${esc(alt)}"`, w || 480, h || 288);
      }
      return;
    }
    if (all(d, "dgm:relIds").length) { this.lost.add("SmartArt"); return; }

    const pics = all(d, "a:blip").length ? all(d, "a:blip") : all(d, "v:imagedata");
    if (!pics.length) this.lost.add("some drawn shapes");
    for (const b of pics) {
      const src = this.images.get(val(b, "r:embed") ?? val(b, "r:id") ?? "");
      if (!src) { this.lost.add("pictures in a format that can't be shown (such as EMF)"); continue; }
      place(`src="${src}" alt="${esc(alt)}"`, pics.length === 1 ? w : 0, h);
    }
  }

  // ---------- blocks ----------

  private blocks(els: Element[], ctx: { cell?: boolean; run?: Run; para?: Para; th?: boolean }): string {
    let out = "";
    let lastStyle: string | undefined;
    // Open lists, outermost first.
    const stack: { tag: string; ilvl: number; key: string; li: boolean }[] = [];
    const closeTo = (depth: number) => {
      while (stack.length > depth) {
        const s = stack.pop()!;
        out += `${s.li ? "</li>" : ""}</${s.tag}>`;
      }
    };
    let quote = false;
    const setQuote = (on: boolean) => {
      if (on !== quote) out += on ? "<blockquote>" : "</blockquote>";
      quote = on;
    };

    for (const el of this.flatten(els)) {
      if (el.nodeName === "w:tbl") {
        closeTo(0);
        setQuote(false);
        out += this.table(el);
        lastStyle = undefined;
        continue;
      }
      if (el.nodeName !== "w:p") continue;
      const pPr = kid(el, "w:pPr");
      const styleId = val(kid(pPr, "w:pStyle")) ?? this.bodyStyleId;
      const direct = this.paraProps(pPr);
      // A table style's spacing sits between the document defaults and the paragraph's style.
      let p = this.stylePara(styleId, merge(this.defaultPara, ctx.para ?? {}));
      const numId = direct.numId ?? p.numId;
      const ilvl = direct.ilvl ?? p.ilvl ?? 0;
      const level = numId && numId !== "0" ? this.levels.get(numId)?.[ilvl] : undefined;
      if (level) p = merge(p, direct.numId ? level.para : merge(level.para, this.stylePara(styleId, {})));
      p = merge(p, direct);
      // An equation on its own line is centred unless it says otherwise.
      const eq = kids(el).find((k) => k.nodeName === "m:oMathPara");
      if (eq && !all(el, "w:t").length) {
        const jc = val(kid(kid(eq, "m:oMathParaPr"), "m:jc"), "m:val");
        if (jc !== "left") p.align = jc === "right" ? "right" : "center";
      }
      const contextual = !!p.contextual;
      if (contextual && lastStyle === styleId) p.before = 0;

      const key = this.styleKey(styleId);
      if (key === "tocHeading") continue; // the contents table here has its own title
      const styleOnly = this.styleRun(styleId, merge(this.defaultRun, ctx.run ?? {}));
      // How the block looks here before any marks are added.
      const base: Run =
        key && key !== "quote" && key !== "toc" ? { ...blockStyle(this.theme, key) }
        : key === "quote" ? { ...styleOnly }
        : { font: this.theme.bodyFont, size: this.theme.bodySize, color: this.styleRun(this.bodyStyleId, this.defaultRun).color, bold: !!ctx.th };

      const tocBefore = this.tocDepth;
      const pieces = this.inline(el, base, styleOnly);
      const inToc = tocBefore >= 0 || this.tocDepth !== -1;
      if (this.tocDepth === -2) this.tocDepth = -1;
      if (inToc || key === "toc") {
        closeTo(0);
        setQuote(false);
        if (!this.tocWritten) out += '<nav data-toc="" data-items="[]"></nav>';
        this.tocWritten = true;
        continue;
      }

      const hasText = pieces.some((x) => !x.block);
      if (p.bottomBorder && !hasText && !p.boxed) {
        closeTo(0);
        out += "<hr>";
        continue;
      }
      if (p.boxed) this.lost.add("boxes around paragraphs");

      const isHeading = !!key && /^h\d$/.test(key);
      const asList = level && !isHeading && level.fmt !== "none";
      if (level && isHeading && level.fmt !== "bullet" && level.text) {
        const label = String(this.count(numId!, ilvl, true));
        if (label && pieces.some((x) => !x.block)) {
          this.lost.add("automatic heading numbers (kept as typed numbers)");
          const i = pieces.findIndex((x) => !x.block);
          pieces[i] = { ...pieces[i], html: `${esc(label)} ${pieces[i].html}` };
        }
      }

      // Contextual spacing: no gap between paragraphs of the same style.
      let after = p.after ?? 0;
      if (contextual) {
        const next = this.nextStyle(el);
        if (next === styleId) after = 0;
      }

      const css: string[] = [];
      const b = key && key !== "quote" ? blockStyle(this.theme, key) : null;
      const expect = {
        before: b ? b.before : 0,
        after: b ? b.after : asList ? LIST_SPACE_AFTER : ctx.cell ? 0 : this.theme.spaceAfter ?? DEFAULT_SPACE_AFTER,
        line: String(b ? b.line : this.theme.lineHeight),
      };
      if (p.align && p.align !== "left") css.push(`text-align: ${p.align}`);
      if (!asList && key !== "quote") {
        if (p.left) css.push(`margin-left: ${round(p.left)}pt`);
        if (p.right) css.push(`margin-right: ${round(p.right)}pt`);
        if (p.first) css.push(`text-indent: ${round(p.first)}pt`);
      }
      if ((p.before ?? 0) !== expect.before) css.push(`margin-top: ${round(p.before ?? 0)}pt`);
      if (after !== expect.after) css.push(`margin-bottom: ${round(after)}pt`);
      const line = p.line ?? "1";
      if (line !== expect.line) css.push(`line-height: ${/pt$/.test(line) ? line : `calc(${line} * var(--lf, 1.2))`}`);

      const tag = isHeading ? key! : "p";
      const attrs =
        (key === "title" || key === "subtitle" ? ` data-style="${key}"` : "") +
        (p.breakBefore ? ' data-break-before=""' : "") +
        (p.shade && key !== "quote" ? ` data-shade="${p.shade}"` : "") +
        (p.bottomBorder && !p.boxed && key !== "quote" ? ` data-line-below="${p.bottomBorder}"` : "") +
        (css.length ? ` style="${css.join("; ")}"` : "");
      let html = "";
      const align = p.align && p.align !== "left" && p.align !== "justify" ? ` data-align="${p.align}"` : "";
      const onlyBlocks = pieces.length > 0 && !hasText;
      // Things the text flows round come before the paragraph they're anchored to.
      const floats = this.floats.splice(0).join("");
      for (const x of pieces) html += x.block ? x.html.replace(/@ALIGN@/g, align) : `<${tag}${attrs}>${x.html}</${tag}>`;
      if (!pieces.length || (onlyBlocks && asList)) html = `<${tag}${attrs}></${tag}>${html}`;
      if (!asList) html = floats + html;
      else html += floats;

      if (asList) {
        setQuote(false);
        const n = this.count(numId!, ilvl, false) as number;
        const bullet = level!.fmt === "bullet";
        const type = ({ lowerLetter: "a", upperLetter: "A", lowerRoman: "i", upperRoman: "I" } as Record<string, string>)[level!.fmt] ?? "1";
        const lkey = `${this.abstractOf.get(numId!)}:${bullet ? "b" : type}`;
        while (stack.length && stack[stack.length - 1].ilvl > ilvl) closeTo(stack.length - 1);
        const top = stack[stack.length - 1];
        if (top && top.ilvl === ilvl && top.key !== lkey) closeTo(stack.length - 1);
        const cur = stack[stack.length - 1];
        if (!cur || cur.ilvl < ilvl) {
          const l = bullet ? { tag: "ul", open: "<ul>" } : { tag: "ol", open: `<ol type="${type}"${n > 1 ? ` start="${n}"` : ""}>` };
          out += l.open;
          stack.push({ tag: l.tag, ilvl, key: lkey, li: false });
        }
        const s = stack[stack.length - 1];
        if (s.li) out += "</li>";
        out += `<li>${html}`;
        s.li = true;
      } else {
        closeTo(0);
        setQuote(key === "quote");
        out += html;
      }

      const sect = kid(pPr, "w:sectPr");
      if (sect) {
        closeTo(0);
        setQuote(false);
        if (val(kid(sect, "w:type")) !== "continuous") out += '<div data-page-break=""></div>';
      }
      lastStyle = styleId;
    }
    closeTo(0);
    setQuote(false);
    return out;
  }

  /** Content controls and similar wrappers are opened up. */
  private *flatten(els: Element[]): Generator<Element> {
    for (const e of els) {
      if (e.nodeName === "w:sdt") yield* this.flatten(kids(kid(e, "w:sdtContent")));
      else if (/^w:(customXml|ins|moveTo)$/.test(e.nodeName)) yield* this.flatten(kids(e));
      else yield e;
    }
  }

  private nextStyle(el: Element): string | undefined {
    for (let n = el.nextSibling; n; n = n.nextSibling)
      if (n.nodeType === 1) return n.nodeName === "w:p" ? val(kid(kid(n as Element, "w:pPr"), "w:pStyle")) ?? this.bodyStyleId : undefined;
    return undefined;
  }

  /** Advances a list's counters; returns the number, or the written label such as "2.1". */
  private count(numId: string, ilvl: number, label: boolean): number | string {
    const id = this.abstractOf.get(numId) ?? numId;
    const lv = this.levels.get(numId)!;
    const c = this.counters.get(id) ?? [];
    this.counters.set(id, c);
    for (let i = 0; i < ilvl; i++) c[i] ??= lv[i]?.start ?? 1;
    c[ilvl] = c[ilvl] === undefined ? lv[ilvl].start : c[ilvl] + 1;
    c.length = ilvl + 1;
    if (!label) return c[ilvl];
    return lv[ilvl].text.replace(/%(\d)/g, (_m, d: string) => formatNumber(c[+d - 1] ?? 1, lv[+d - 1]?.fmt ?? "decimal"));
  }

  // ---------- tables ----------

  private table(t: Element): string {
    const pr = kid(t, "w:tblPr");
    const style = this.chain(val(kid(pr, "w:tblStyle")));
    const grid = kids(kid(t, "w:tblGrid")).map((g) => Math.round((num(val(g, "w:w")) ?? 0) / 15));
    const rows = [...this.flatten(kids(t))].filter((r) => r.nodeName === "w:tr");

    // Borders: from the table itself, or else its style, or any one cell.
    const drawn = (b: Element | undefined) => (b ? kids(b).some((s) => !/^(nil|none)$/.test(val(s) ?? "none")) : undefined);
    const styleBorders = [...style].reverse().map((s) => drawn(kid(kid(s.el, "w:tblPr"), "w:tblBorders"))).find((x) => x !== undefined);
    const conditional = style.some((s) => all(s.el, "w:tcBorders").some((b) => drawn(b)));
    const borders = drawn(kid(pr, "w:tblBorders")) ?? (styleBorders || conditional || all(t, "w:tcBorders").some((b) => drawn(b)));

    // Style parts such as a coloured first row.
    const look = kid(pr, "w:tblLook");
    const hex = parseInt(val(look) ?? "04A0", 16);
    const flag = (name: string, bit: number) => { const v = val(look, `w:${name}`); return v !== undefined ? /^(1|true|on)$/.test(v) : !!(hex & bit); };
    const on: Record<string, boolean> = { firstRow: flag("firstRow", 0x20), lastRow: flag("lastRow", 0x40), firstCol: flag("firstColumn", 0x80), lastCol: flag("lastColumn", 0x100), band1Horz: !flag("noHBand", 0x200) };
    const part = (name: string): { run: Run; fill?: string } => {
      const out: { run: Run; fill?: string } = { run: {} };
      for (const s of style)
        for (const c of kids(s.el))
          if (c.nodeName === "w:tblStylePr" && val(c, "w:type") === name) {
            out.run = merge(out.run, this.runProps(kid(c, "w:rPr")));
            out.fill = hexFill(kid(kid(c, "w:tcPr"), "w:shd")) ?? out.fill;
          }
      return out;
    };
    const parts = Object.fromEntries(Object.keys(on).filter((k) => on[k]).map((k) => [k, part(k)]));
    const tableRun = style.reduce((a, s) => merge(a, s.run), {} as Run);
    const tablePara = style.reduce((a, s) => merge(a, s.para), {} as Para);
    const tableFill = [...style].reverse().map((s) => hexFill(kid(kid(s.el, "w:tcPr"), "w:shd"))).find(Boolean);

    // Lay the cells out on the grid first, so vertical merges can be measured.
    interface Cell { el: Element; col: number; span: number; rows: number; skip: boolean }
    const laid: Cell[][] = [];
    const above: (Cell | undefined)[] = [];
    rows.forEach((r) => {
      const line: Cell[] = [];
      let col = num(val(kid(kid(r, "w:trPr"), "w:gridBefore"))) ?? 0;
      for (const c of [...this.flatten(kids(r))].filter((k) => k.nodeName === "w:tc")) {
        const tcPr = kid(c, "w:tcPr");
        const span = num(val(kid(tcPr, "w:gridSpan"))) ?? 1;
        const vm = kid(tcPr, "w:vMerge");
        const cell: Cell = { el: c, col, span, rows: 1, skip: false };
        const up = above[col];
        if (vm && val(vm) !== "restart" && up) {
          up.rows++;
          cell.skip = true;
        } else for (let i = 0; i < span; i++) above[col + i] = vm ? cell : undefined;
        line.push(cell);
        col += span;
      }
      laid.push(line);
    });

    let html = "";
    rows.forEach((r, ri) => {
      const header = toggle(kid(kid(r, "w:trPr"), "w:tblHeader")) ?? false;
      html += "<tr>";
      laid[ri].forEach((c, ci) => {
        if (c.skip) return;
        const tcPr = kid(c.el, "w:tcPr");
        const names = [
          parts.band1Horz && (ri - (on.firstRow ? 1 : 0)) % 2 === 0 && !(on.firstRow && ri === 0) ? "band1Horz" : "",
          parts.firstCol && ci === 0 ? "firstCol" : "", parts.lastCol && ci === laid[ri].length - 1 ? "lastCol" : "",
          parts.lastRow && ri === rows.length - 1 ? "lastRow" : "", parts.firstRow && ri === 0 ? "firstRow" : "",
        ].filter(Boolean);
        let run = tableRun;
        let fill = tableFill;
        for (const n of names) {
          run = merge(run, parts[n].run);
          fill = parts[n].fill ?? fill;
        }
        fill = hexFill(kid(tcPr, "w:shd")) ?? fill;
        // A header cell here is always bold, so it's only used where Word's is too.
        const runs = all(c.el, "w:r").filter((x) => all(x, "w:t").length);
        const th = header && runs.every((x) => toggle(kid(kid(x, "w:rPr"), "w:b")) ?? run.bold ?? false);
        const tag = th ? "th" : "td";
        const widths = grid.slice(c.col, c.col + c.span);
        const attrs =
          (c.span > 1 ? ` colspan="${c.span}"` : "") + (c.rows > 1 ? ` rowspan="${c.rows}"` : "") +
          (widths.length === c.span && widths.every((w) => w > 0) ? ` colwidth="${widths.join(",")}"` : "") +
          (fill && fill !== "#ffffff" && !(th && fill === "#f2f2f2") ? ` style="background-color: ${fill}"` : "");
        html += `<${tag}${attrs}>${this.blocks(kids(c.el), { cell: true, run, para: tablePara, th }) || "<p></p>"}</${tag}>`;
      });
      html += "</tr>";
    });
    return `<table${borders ? "" : ' data-no-borders=""'}><tbody>${html}</tbody></table>`;
  }

  // ---------- sections, headers and footers ----------

  private async headerFooter(sect: Element | undefined, kind: "header" | "footer", type: string): Promise<{ text: string; align: Side; picture?: HfPicture; room: number } | undefined> {
    const ref = kids(sect).find((k) => k.nodeName === `w:${kind}Reference` && (val(k, "w:type") ?? "default") === type);
    const target = this.rels.get(val(ref, "r:id") ?? "")?.target;
    if (!target) return undefined;
    const path = this.partPath(target);
    const doc = await this.xml(path);
    if (!doc) return undefined;

    const sideOf = (p: Element, tabs = 0): Side => {
      const pPr = kid(p, "w:pPr");
      const a = merge(this.stylePara(val(kid(pPr, "w:pStyle")) ?? this.bodyStyleId, this.defaultPara), this.paraProps(pPr)).align;
      // Word's header style has a centre and a right tab stop.
      return a === "center" || a === "right" ? a : tabs === 1 ? "center" : tabs > 1 ? "right" : "left";
    };
    let picture: HfPicture | undefined;
    let room = 0;
    const drawings = [...all(doc, "w:drawing"), ...all(doc, "w:pict")];
    if (drawings.length) {
      const images = await this.readImages(await this.readRels(path.replace(/([^/]+)$/, "_rels/$1.rels")));
      for (const d of drawings) {
        const src = images.get(val(all(d, "a:blip")[0], "r:embed") ?? "");
        const ext = all(d, "wp:extent")[0];
        const width = (num(val(ext, "cx")) ?? 0) / 9525, height = (num(val(ext, "cy")) ?? 0) / 9525;
        if (!src || picture || !width || !height) { this.lost.add(`some pictures or shapes in the ${kind}`); continue; }
        let p: Element | null = d;
        while (p && p.nodeName !== "w:p") p = p.parentNode as Element | null;
        const anchor = all(d, "wp:anchor")[0];
        const named = kid(kid(anchor, "wp:positionH"), "wp:align")?.textContent?.trim();
        const middle = ((Number(all(anchor, "wp:posOffset")[0]?.textContent ?? 0) || 0) / 9525 + width / 2) / this.textWidth;
        const align: Side = !anchor ? (p ? sideOf(p) : "left") : named ? (named === "center" ? "center" : named === "right" ? "right" : "left") : middle > 0.6 ? "right" : middle < 0.4 ? "left" : "center";
        picture = { src, width: Math.round(width), height: Math.round(height), align };
        // A picture in the line pushes the text of the page down; a floating one doesn't.
        if (!anchor) room = (height / 96) * 25.4;
      }
    }

    let align: Side | undefined;
    const lines = all(doc, "w:p").map((p) => {
      let t = "";
      let tabs = 0;
      let instr: string | null = null;
      const field = (code: string) => (/\bNUMPAGES\b/.test(code) ? "{PAGES}" : /\bPAGE\b/.test(code) ? "{PAGE}" : "");
      const walk = (e: Element) => {
        for (const c of kids(e)) {
          if (c.nodeName === "w:fldChar") {
            const k = val(c, "w:fldCharType");
            if (k === "begin") instr = "";
            else if (k === "end") { t += field(instr ?? ""); instr = null; }
          } else if (c.nodeName === "w:instrText") instr = (instr ?? "") + (c.textContent ?? "");
          else if (c.nodeName === "w:t") { if (instr === null || !field(instr)) t += c.textContent ?? ""; }
          else if (c.nodeName === "w:tab") { if (!t.trim()) tabs++; t += "   "; }
          else if (c.nodeName === "w:fldSimple" && field(val(c, "w:instr") ?? "")) t += field(val(c, "w:instr")!);
          else if (!/^w:(pPr|rPr|del|p|drawing|pict)$/.test(c.nodeName)) walk(c);
        }
      };
      walk(p);
      if (t.trim()) align ??= sideOf(p, tabs);
      return t.trim();
    });
    return { text: lines.filter(Boolean).join("  "), align: align ?? "center", picture, room: room ? room + (lines.some(Boolean) ? 6 : 0) : 0 };
  }

  private pageSetup(sect: Element | undefined): Partial<PageSetup> | undefined {
    const mm = (v: string | undefined) => { const n = num(v); return n === undefined ? undefined : Math.round((n / 1440) * 254) / 10; };
    const sz = kid(sect, "w:pgSz");
    const mar = kid(sect, "w:pgMar");
    const out: Partial<PageSetup> = {};
    const w = mm(val(sz, "w:w")), h = mm(val(sz, "w:h"));
    if (w && h) {
      const land = val(sz, "w:orient") === "landscape" || w > h;
      const [sw, sh] = w > h ? [h, w] : [w, h];
      const sizes = Object.entries(PAGE_SIZES_MM) as [PageSetup["size"], [number, number]][];
      const near = sizes.map(([k, [a, b]]) => [k, Math.abs(a - sw) + Math.abs(b - sh)] as const).sort((a, b) => a[1] - b[1])[0];
      if (near[1] > 6) this.lost.add(`the paper size (${Math.round(sw)} × ${Math.round(sh)} mm, shown as ${near[0]})`);
      out.size = near[0];
      out.orientation = land ? "landscape" : "portrait";
    }
    const m = { top: mm(val(mar, "w:top")), right: mm(val(mar, "w:right")), bottom: mm(val(mar, "w:bottom")), left: mm(val(mar, "w:left")) };
    if (m.top !== undefined && m.right !== undefined && m.bottom !== undefined && m.left !== undefined)
      out.margins = { top: Math.abs(m.top), right: m.right, bottom: Math.abs(m.bottom), left: m.left };
    return Object.keys(out).length ? out : undefined;
  }

  async read(): Promise<ImportResult> {
    const doc = await this.xml("word/document.xml");
    const body = all(doc, "w:body")[0];
    if (!body) throw new Error("This doesn't look like a Word document.");
    this.rels = await this.readRels("word/_rels/document.xml.rels");
    await this.readStyles();
    await this.readNumbering();
    await this.readNotes();
    this.images = await this.readImages();
    for (const [id, r] of this.rels) {
      if (!/(^|\/)charts\/[^/]+\.xml$/.test(r.target)) continue;
      const chart = await this.xml(this.partPath(r.target));
      if (chart) this.charts.set(id, chart);
    }
    const lastSect = all(body, "w:sectPr").pop();
    const px = (e: Element | undefined, n: string, d: number) => (num(val(e, n)) ?? d) / 15;
    const mar = kid(lastSect, "w:pgMar");
    this.textWidth = Math.max(100, px(kid(lastSect, "w:pgSz"), "w:w", 11906) - px(mar, "w:left", 1440) - px(mar, "w:right", 1440));
    const html = this.blocks(kids(body), {}) + this.floats.splice(0).join("");

    const sections = all(body, "w:sectPr");
    const sect = sections[sections.length - 1];
    const shape = (s: Element) => JSON.stringify([val(kid(s, "w:pgSz"), "w:w"), val(kid(s, "w:pgSz"), "w:h"), val(kid(s, "w:cols"), "w:num") ?? "1"]);
    if (new Set(sections.map(shape)).size > 1) this.lost.add("sections with their own page size, orientation or columns");
    // Later sections usually inherit their header and footer from the first one that has them.
    const withRef = (kind: string, type: string) => [...sections].reverse().find((s) => kids(s).some((k) => k.nodeName === `w:${kind}Reference` && (val(k, "w:type") ?? "default") === type));
    const hf = (kind: "header" | "footer", type: string) => this.headerFooter(withRef(kind, type), kind, type);
    const titlePg = toggle(kid(sect, "w:titlePg")) ?? false;
    const cols = num(val(kid(sect, "w:cols"), "w:num")) ?? 1;
    if (withRef("header", "even") && all(await this.xml("word/settings.xml"), "w:evenAndOddHeaders").length) this.lost.add("separate headers for odd and even pages");
    const [head, foot] = [await hf("header", "default"), await hf("footer", "default")];
    const [head1, foot1] = titlePg ? [await hf("header", "first"), await hf("footer", "first")] : [undefined, undefined];
    const page = this.pageSetup(sect);
    // A tall header or footer pushes the text away from it, so the margin has to be as big.
    const edge = (n: string) => ((num(val(kid(sect, "w:pgMar"), n)) ?? 708) / 1440) * 25.4;
    const need = (n: string, ...parts: ({ room: number } | undefined)[]) => { const r = Math.max(0, ...parts.map((x) => x?.room ?? 0)); return r ? Math.round((edge(n) + r) * 10) / 10 : 0; };
    if (page?.margins) {
      page.margins.top = Math.max(page.margins.top, need("w:header", head, head1));
      page.margins.bottom = Math.max(page.margins.bottom, need("w:footer", foot, foot1));
    }
    const extras: Partial<DocSettings> = {};
    const side = (a: typeof head, b: typeof head) => (a?.text ? a.align : b?.text ? b.align : "center");
    if (side(head, head1) !== "center") extras.headerAlign = side(head, head1);
    if (side(foot, foot1) !== "center") extras.footerAlign = side(foot, foot1);
    if (head?.picture) extras.headerPicture = head.picture;
    if (foot?.picture) extras.footerPicture = foot.picture;
    if (head1?.picture) extras.firstHeaderPicture = head1.picture;
    if (foot1?.picture) extras.firstFooterPicture = foot1.picture;
    return {
      html,
      warnings: [],
      lost: [...this.lost],
      page,
      columns: (cols >= 3 ? 3 : cols === 2 ? 2 : 1),
      theme: this.theme,
      header: head?.text,
      footer: foot?.text,
      extras,
      ...(titlePg ? { differentFirst: true, firstHeader: head1?.text ?? "", firstFooter: foot1?.text ?? "" } : {}),
    };
  }
}

function formatNumber(n: number, fmt: string): string {
  if (/Letter$/.test(fmt)) {
    const s = String.fromCharCode(97 + ((n - 1) % 26)).repeat(Math.floor((n - 1) / 26) + 1);
    return fmt === "upperLetter" ? s.toUpperCase() : s;
  }
  if (/Roman$/.test(fmt)) {
    let s = "";
    for (const [v, r] of [[1000, "m"], [900, "cm"], [500, "d"], [400, "cd"], [100, "c"], [90, "xc"], [50, "l"], [40, "xl"], [10, "x"], [9, "ix"], [5, "v"], [4, "iv"], [1, "i"]] as const)
      while (n >= v) { s += r; n -= v; }
    return fmt === "upperRoman" ? s.toUpperCase() : s;
  }
  return fmt === "decimalZero" && n < 10 ? `0${n}` : String(n);
}

export async function readDocx(buf: ArrayBuffer | Uint8Array): Promise<ImportResult> {
  return new DocxReader(await JSZip.loadAsync(buf)).read();
}
