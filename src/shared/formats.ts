// The file types the app opens and saves, shared by Windows and Android.
import type { DocFormat, SaveFormat } from "./types";

/** File extension (lower case, no dot) to the format it opens as. */
export const OPEN_EXTENSIONS: Record<string, DocFormat> = {
  docx: "docx", docm: "docx", dotx: "docx", dotm: "docx",
  odt: "odt", ott: "odt",
  rtf: "rtf",
  html: "html", htm: "html", xhtml: "html",
  md: "md", markdown: "md",
  txt: "txt", text: "txt", log: "txt",
  csv: "csv", tsv: "csv",
};

/** Formats read as bytes (base64); the rest are read as text. */
export const BINARY_FORMATS: DocFormat[] = ["docx", "odt"];

/** Extensions that Save can write back to in place. Others (templates, CSV…) are saved as a new .docx. */
export const SAVE_IN_PLACE = /\.(docx|odt|rtf|html?|md|markdown|txt)$/i;

export const SAVE_FORMATS: Record<SaveFormat | "pdf", { name: string; ext: string; mime: string }> = {
  docx: { name: "Word Document", ext: "docx", mime: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" },
  dotx: { name: "Word Template", ext: "dotx", mime: "application/vnd.openxmlformats-officedocument.wordprocessingml.template" },
  odt: { name: "OpenDocument Text", ext: "odt", mime: "application/vnd.oasis.opendocument.text" },
  rtf: { name: "Rich Text Format", ext: "rtf", mime: "application/rtf" },
  html: { name: "Web Page", ext: "html", mime: "text/html" },
  md: { name: "Markdown", ext: "md", mime: "text/markdown" },
  txt: { name: "Plain Text", ext: "txt", mime: "text/plain" },
  epub: { name: "EPUB e-book", ext: "epub", mime: "application/epub+zip" },
  pdf: { name: "PDF", ext: "pdf", mime: "application/pdf" },
};

export const OPEN_DESCRIPTION = "Word (.docx, .dotx, .docm), OpenDocument (.odt), Rich Text (.rtf), web page, Markdown, text or CSV files";

/** The format a file name opens as, or undefined. */
export function formatForName(name: string): DocFormat | undefined {
  const ext = name.match(/\.([^.\\/]+)$/)?.[1]?.toLowerCase() ?? "";
  return OPEN_EXTENSIONS[ext];
}
