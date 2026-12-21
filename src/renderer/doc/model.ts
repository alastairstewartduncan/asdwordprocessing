// Document-level settings that live alongside the editor content.
import type { JSONContent } from "@tiptap/core";
import type { PageSetup } from "../../shared/types";

export interface DocSettings {
  page: PageSetup;
  columns: 1 | 2 | 3;
  /** Header and footer text. {PAGE} and {PAGES} become page numbers. */
  header: string;
  footer: string;
  pageNumbers: boolean;
  /** The first page has its own header and footer (often a letterhead, or nothing). */
  differentFirst?: boolean;
  firstHeader?: string;
  firstFooter?: string;
  theme: string;
  /** Fonts and styles read from an opened Word document. Used instead of `theme` until another is picked. */
  custom?: DocTheme;
  title: string;
  author: string;
}

export interface DocTheme {
  id: string;
  name: string;
  bodyFont: string;
  headingFont: string;
  /** Body size in points. */
  bodySize: number;
  headingColor: string;
  /** Line spacing as Word counts it: 1 is single spacing. */
  lineHeight: number;
  /** Space after each paragraph, in points. */
  spaceAfter?: number;
  /** Changes to the built-in look of headings, titles and so on. */
  styles?: Partial<Record<StyleKey, Partial<BlockStyle>>>;
}

export type StyleKey = "h1" | "h2" | "h3" | "h4" | "h5" | "h6" | "title" | "subtitle";
export const STYLE_KEYS: StyleKey[] = ["h1", "h2", "h3", "h4", "h5", "h6", "title", "subtitle"];

/** How a paragraph style looks. Sizes and spacing are in points. */
export interface BlockStyle {
  font: string;
  size: number;
  color: string;
  bold: boolean;
  italic: boolean;
  before: number;
  after: number;
  line: number;
}

const HEADING_SIZES = [20, 16, 14, 12, 11, 11];

/** The full look of a heading, title or subtitle in a theme. */
export function blockStyle(t: DocTheme, key: StyleKey): BlockStyle {
  const base: BlockStyle =
    key === "title" ? { font: t.headingFont, size: 28, color: t.headingColor, bold: false, italic: false, before: 0, after: 6, line: 1 }
    : key === "subtitle" ? { font: t.headingFont, size: 14, color: "#595959", bold: false, italic: false, before: 0, after: 10, line: 1 }
    : { font: t.headingFont, size: HEADING_SIZES[+key[1] - 1], color: t.headingColor, bold: true, italic: false, before: 14, after: 6, line: 1 };
  return { ...base, ...t.styles?.[key] };
}

export const DEFAULT_SPACE_AFTER = 8;
/** Space after list items, in points. */
export const LIST_SPACE_AFTER = 2;

/**
 * Word measures line spacing against the font's own line height; CSS measures it against
 * the font size. This is the ratio between them, so pages hold the same number of lines.
 */
export function lineFactor(font: string): number {
  const f: Record<string, number> = {
    "times new roman": 1.15, arial: 1.15, "courier new": 1.133, cambria: 1.172, georgia: 1.136, garamond: 1.125,
    calibri: 1.22, "calibri light": 1.22, verdana: 1.215, tahoma: 1.207, "segoe ui": 1.33, "segoe ui semibold": 1.33, "trebuchet ms": 1.16,
  };
  return f[font.toLowerCase()] ?? 1.2;
}

export const THEMES: DocTheme[] = [
  { id: "classic", name: "Classic", bodyFont: "Times New Roman", headingFont: "Times New Roman", bodySize: 12, headingColor: "#000000", lineHeight: 1.15 },
  { id: "modern", name: "Modern", bodyFont: "Calibri", headingFont: "Calibri Light", bodySize: 11, headingColor: "#1f4e79", lineHeight: 1.15 },
  { id: "professional", name: "Professional", bodyFont: "Cambria", headingFont: "Calibri", bodySize: 11, headingColor: "#2e3a59", lineHeight: 1.2 },
  { id: "elegant", name: "Elegant", bodyFont: "Garamond", headingFont: "Georgia", bodySize: 12, headingColor: "#5a3e2b", lineHeight: 1.3 },
  { id: "clean", name: "Clean", bodyFont: "Segoe UI", headingFont: "Segoe UI Semibold", bodySize: 10.5, headingColor: "#0f6cbd", lineHeight: 1.3 },
  { id: "typewriter", name: "Typewriter", bodyFont: "Courier New", headingFont: "Courier New", bodySize: 11, headingColor: "#222222", lineHeight: 1.2 },
];

export function themeById(id: string): DocTheme {
  return THEMES.find((t) => t.id === id) ?? THEMES[0];
}

/** The fonts and styles a document uses. */
export function themeOf(d: Pick<DocSettings, "theme" | "custom">): DocTheme {
  return d.custom ?? themeById(d.theme);
}

const cssFont = (f: string) => `"${f.replace(/["\\]/g, "")}"`;

/** Style rules for the document's headings, title and subtitle, under the given selector. */
export function themeCss(t: DocTheme, scope: string): string {
  return STYLE_KEYS.map((k) => {
    const s = blockStyle(t, k);
    const sel = k[0] === "h" ? `${scope} ${k}` : `${scope} p[data-style="${k}"]`;
    return `${sel} { font-family: ${cssFont(s.font)}, sans-serif; font-size: ${s.size}pt; color: ${s.color}; font-weight: ${s.bold ? 700 : 400}; font-style: ${s.italic ? "italic" : "normal"}; margin: ${s.before}pt 0 ${s.after}pt; line-height: ${(s.line * lineFactor(s.font)).toFixed(3)}; }`;
  }).join("\n");
}

/** What the header or footer says on a page, before page numbers are filled in. */
export function headerText(d: DocSettings, first = false): string {
  return first && d.differentFirst ? d.firstHeader ?? "" : d.header;
}
export function footerText(d: DocSettings, first = false): string {
  if (first && d.differentFirst) return d.firstFooter ?? "";
  return d.footer || (d.pageNumbers ? "Page {PAGE} of {PAGES}" : "");
}

export function defaultDocSettings(page: PageSetup, theme = "classic"): DocSettings {
  return {
    page: structuredClone(page),
    columns: 1,
    header: "",
    footer: "",
    pageNumbers: false,
    theme,
    title: "",
    author: "",
  };
}

export const PAGE_SIZES_MM: Record<PageSetup["size"], [number, number]> = {
  A4: [210, 297],
  Letter: [215.9, 279.4],
  Legal: [215.9, 355.6],
  A5: [148, 210],
};

export interface ImageInfo {
  width: number;
  height: number;
}

/** Collect headings for a table of contents. */
export function collectHeadings(doc: JSONContent): { level: number; text: string }[] {
  const out: { level: number; text: string }[] = [];
  const walk = (n: JSONContent) => {
    if (n.type === "heading") out.push({ level: n.attrs?.level ?? 1, text: nodeText(n) });
    n.content?.forEach(walk);
  };
  walk(doc);
  return out.filter((h) => h.text.trim());
}

export function nodeText(n: JSONContent): string {
  if (n.type === "text") {
    // Deleted (tracked) text isn't part of the visible document.
    if (n.marks?.some((m) => m.type === "deletion")) return "";
    return n.text ?? "";
  }
  if (n.type === "hardBreak") return "\n";
  return (n.content ?? []).map(nodeText).join("");
}

/** Footnote texts in document order. */
export function collectFootnotes(doc: JSONContent): string[] {
  const out: string[] = [];
  const walk = (n: JSONContent) => {
    if (n.type === "footnote") out.push(n.attrs?.text ?? "");
    n.content?.forEach(walk);
  };
  walk(doc);
  return out;
}

export interface TocItem {
  level: number;
  text: string;
  page?: number;
}

export interface CommentInfo {
  id: string;
  author: string;
  date: string;
  text: string;
}

/** Comments are stored on the comment mark itself; gather the unique ones in document order. */
export function collectComments(doc: JSONContent): CommentInfo[] {
  const seen = new Map<string, CommentInfo>();
  const walk = (n: JSONContent) => {
    for (const m of n.marks ?? []) {
      if (m.type === "comment" && m.attrs?.id && !seen.has(m.attrs.id)) {
        seen.set(m.attrs.id, {
          id: m.attrs.id,
          author: m.attrs.author ?? "",
          date: m.attrs.date ?? "",
          text: m.attrs.text ?? "",
        });
      }
    }
    n.content?.forEach(walk);
  };
  walk(doc);
  return [...seen.values()];
}

export function fillTokens(s: string, page: number | string, pages: number | string) {
  return s.replace(/\{PAGE\}/g, String(page)).replace(/\{PAGES\}/g, String(pages));
}
