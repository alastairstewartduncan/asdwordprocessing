// Reading documents into editor HTML.
import mammoth from "mammoth/mammoth.browser.js";
import { marked } from "marked";
import type { OpenedFile, PageSetup } from "../../shared/types";
import type { DocSettings, DocTheme } from "../doc/model";
import { readDocx } from "./import-docx";
import { importOdt } from "./import-odt";
import { importRtf } from "./import-rtf";
import { parseCsv } from "../features/text-tools";

export interface ImportResult {
  html: string;
  warnings: string[];
  page?: Partial<PageSetup>;
  header?: string;
  footer?: string;
  differentFirst?: boolean;
  firstHeader?: string;
  firstFooter?: string;
  /** Header and footer pictures and alignment. */
  extras?: Partial<DocSettings>;
  columns?: 1 | 2 | 3;
  /** The document's own fonts and styles. */
  theme?: DocTheme;
  /** Parts of the file the app can't keep, in plain words. Saving over the original would lose them. */
  lost?: string[];
}

function base64ToArrayBuffer(b64: string): ArrayBuffer {
  const bin = atob(b64);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  return bytes.buffer;
}

export async function importFile(file: OpenedFile): Promise<ImportResult> {
  switch (file.format) {
    case "docx":
      return importDocx(base64ToArrayBuffer(file.data));
    case "html": {
      const doc = new DOMParser().parseFromString(file.data, "text/html");
      doc.querySelectorAll("script,style,link,meta,iframe,object,embed,.footnotes").forEach((e) => e.remove());
      return { html: doc.body.innerHTML, warnings: [] };
    }
    case "odt":
      return importOdt(base64ToArrayBuffer(file.data));
    case "rtf":
      return { ...importRtf(file.data), lost: ["some Rich Text formatting (such as headers, pictures and spacing)"] };
    case "csv":
      return { html: csvToTable(file.data, /\.tsv$/i.test(file.name) ? "\t" : undefined), warnings: [] };
    case "md":
      return { html: await marked.parse(file.data, { gfm: true }), warnings: [] };
    case "txt":
      return {
        html: file.data
          .split(/\r?\n/)
          .map((line) => `<p>${escapeHtml(line) || ""}</p>`)
          .join(""),
        warnings: [],
      };
  }
}

/** A CSV file becomes a table, with the first row as the header. */
export function csvToTable(text: string, delimiter?: string): string {
  const rows = parseCsv(text.replace(/^\uFEFF/, ""), delimiter);
  if (!rows.length) return "<p></p>";
  const cols = Math.max(...rows.map((r) => r.length));
  const cell = (tag: string, v: string) => `<${tag}><p>${escapeHtml(v)}</p></${tag}>`;
  const pad = (r: string[]) => [...r, ...Array(cols - r.length).fill("")];
  const [head, ...body] = rows;
  return `<table><tbody><tr>${pad(head).map((v) => cell("th", v)).join("")}</tr>${body.map((r) => `<tr>${pad(r).map((v) => cell("td", v)).join("")}</tr>`).join("")}</tbody></table><p></p>`;
}

export function escapeHtml(s: string) {
  return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

const STYLE_MAP = [
  "p[style-name='Title'] => h1:fresh",
  "p[style-name='Subtitle'] => h2:fresh",
  "p[style-name='Quote'] => blockquote > p:fresh",
  "p[style-name='Intense Quote'] => blockquote > p:fresh",
  "r[style-name='Strong'] => strong",
  "u => u",
  "strike => s",
];

export async function importDocx(buf: ArrayBuffer): Promise<ImportResult> {
  try {
    return await readDocx(buf);
  } catch (err) {
    // An unusual file: fall back to reading just the text and basic structure.
    console.warn("Falling back to the simple Word reader", err);
    const result = await mammoth.convertToHtml({ arrayBuffer: buf }, { styleMap: STYLE_MAP, includeDefaultStyleMap: true });
    return { html: result.value, warnings: [], lost: ["fonts, colours and page layout"] };
  }
}
