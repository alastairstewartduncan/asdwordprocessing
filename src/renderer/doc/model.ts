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
  theme: string;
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
  lineHeight: number;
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
