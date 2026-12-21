// Reading documents into editor HTML.
import mammoth from "mammoth/mammoth.browser.js";
import JSZip from "jszip";
import { marked } from "marked";
import type { OpenedFile, PageSetup } from "../../shared/types";
import { importOdt } from "./import-odt";
import { importRtf } from "./import-rtf";
import { parseCsv } from "../features/text-tools";

export interface ImportResult {
  html: string;
  warnings: string[];
  page?: Partial<PageSetup>;
  header?: string;
  footer?: string;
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
      doc.querySelectorAll("script,style,link,meta,iframe,object,embed").forEach((e) => e.remove());
      return { html: doc.body.innerHTML, warnings: [] };
    }
    case "odt":
      return importOdt(base64ToArrayBuffer(file.data));
    case "rtf":
      return importRtf(file.data);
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
  const result = await mammoth.convertToHtml(
    { arrayBuffer: buf },
    { styleMap: STYLE_MAP, includeDefaultStyleMap: true },
  );
  const extra = await readDocxLayout(buf).catch(() => ({}));
  const warnings = result.messages
    .filter((m: { type: string }) => m.type === "warning")
    .map((m: { message: string }) => m.message)
    .filter((m: string) => !/Unrecognised (paragraph|run) style/.test(m));
  return { html: addAlignment(result.value), warnings, ...extra };
}

// Mammoth drops alignment; that's acceptable for a first version.
function addAlignment(html: string) {
  return html;
}

/** Reads page size, margins and the first header/footer text straight from the docx XML. */
async function readDocxLayout(buf: ArrayBuffer): Promise<Partial<ImportResult>> {
  const zip = await JSZip.loadAsync(buf);
  const xml = await zip.file("word/document.xml")?.async("string");
  if (!xml) return {};
  const out: Partial<ImportResult> = {};
  const twipToMm = (t: string | null) => (t ? Math.round((parseInt(t, 10) / 1440) * 25.4 * 10) / 10 : undefined);
  const pgSz = /<w:pgSz\b([^>]*)\/?>/.exec(xml)?.[1] ?? "";
  const pgMar = /<w:pgMar\b([^>]*)\/?>/.exec(xml)?.[1] ?? "";
  const attr = (s: string, name: string) => new RegExp(`w:${name}="([^"]+)"`).exec(s)?.[1] ?? null;
  const w = twipToMm(attr(pgSz, "w"));
  const h = twipToMm(attr(pgSz, "h"));
  if (w && h) {
    const landscape = attr(pgSz, "orient") === "landscape" || w > h;
    const [sw, sh] = landscape ? [h, w] : [w, h];
    const size: PageSetup["size"] =
      Math.abs(sw - 215.9) < 3 && Math.abs(sh - 279.4) < 3 ? "Letter"
      : Math.abs(sw - 215.9) < 3 && Math.abs(sh - 355.6) < 3 ? "Legal"
      : Math.abs(sw - 148) < 3 ? "A5" : "A4";
    out.page = { size, orientation: landscape ? "landscape" : "portrait" };
  }
  const top = twipToMm(attr(pgMar, "top"));
  const right = twipToMm(attr(pgMar, "right"));
  const bottom = twipToMm(attr(pgMar, "bottom"));
  const left = twipToMm(attr(pgMar, "left"));
  if (top !== undefined && right !== undefined && bottom !== undefined && left !== undefined) {
    out.page = { ...(out.page ?? {}), margins: { top, right, bottom, left } };
  }
  const text = async (re: RegExp) => {
    const name = Object.keys(zip.files).find((n) => re.test(n));
    if (!name) return undefined;
    const x = await zip.file(name)!.async("string");
    const hasPage = /PAGE\b/.test(x);
    const hasPages = /NUMPAGES\b/.test(x);
    let t = [...x.matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/g)].map((m) => m[1]).join("");
    if (hasPage && !t.includes("{PAGE}")) t = (t ? t + " " : "") + "{PAGE}";
    if (hasPages) t = t.replace(/\s*$/, " of {PAGES}").replace(/of\s+of/, "of");
    return decodeXml(t).trim() || undefined;
  };
  out.header = await text(/^word\/header\d*\.xml$/);
  out.footer = await text(/^word\/footer\d*\.xml$/);
  return out;
}

function decodeXml(s: string) {
  return s.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, "&");
}
