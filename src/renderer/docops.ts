// Opening, saving, exporting, printing, autosave, recovery and version history.
import type { JSONContent } from "@tiptap/core";
import { DOMSerializer } from "@tiptap/pm/model";
import { EditorState } from "@tiptap/pm/state";
import type { SaveFormat } from "../shared/types";
import { SAVE_IN_PLACE } from "../shared/formats";
import { S, docKey } from "./state";
import { defaultDocSettings, hfLayout, hfPictures, themeOf, type DocSettings, type ImageInfo, type TocItem } from "./doc/model";
import { chartAlt, chartSvg, parseChart, parseShape, shapeSvg, svgUrl } from "./doc/graphics";
import { latexToText } from "./doc/math";
import { exportDocx } from "./io/docx-export";
import { exportHtml, exportMarkdown, exportOdt, exportRtf } from "./io/exporters";
import { docxToDotx, exportEpub } from "./io/export-extra";
import { importFile } from "./io/importers";
import { TEMPLATES, type Template } from "./features/templates";
import { layoutPages, syncContents } from "./layout";
import { alertBox, h, openDialog, toast } from "./ui/dom";

// ---------- images ----------

const imageSizes = new Map<string, ImageInfo>();

function loadSize(src: string): Promise<void> {
  if (imageSizes.has(src)) return Promise.resolve();
  return new Promise((resolve) => {
    const img = new Image();
    img.onload = () => {
      imageSizes.set(src, { width: img.naturalWidth || 400, height: img.naturalHeight || 300 });
      resolve();
    };
    img.onerror = () => resolve();
    img.src = src;
  });
}

async function ensureImageSizes(doc: JSONContent, settings: DocSettings) {
  const srcs: string[] = [];
  const walk = (n: JSONContent) => {
    if (n.type === "image" && n.attrs?.src) srcs.push(n.attrs.src);
    n.content?.forEach(walk);
  };
  walk(doc);
  await Promise.all([...srcs, ...hfPictures(settings).map((p) => p.src)].map(loadSize));
}

const OFFICE_IMAGE = /^data:image\/(png|jpe?g|gif|bmp)[;,]/i;

/** Office formats can't hold every picture type (WebP, SVG…), so those are saved as PNG. */
async function officeImages(doc: JSONContent, settings: DocSettings): Promise<{ json: JSONContent; doc: DocSettings }> {
  const png = new Map<string, string>();
  const find = (n: JSONContent) => {
    const src = n.type === "image" ? String(n.attrs?.src ?? "") : "";
    if (src && !OFFICE_IMAGE.test(src)) png.set(src, "");
    n.content?.forEach(find);
  };
  find(doc);
  for (const p of hfPictures(settings)) if (!OFFICE_IMAGE.test(p.src)) png.set(p.src, "");
  if (!png.size) return { json: doc, doc: settings };
  await Promise.all([...png.keys()].map((src) => new Promise<void>((done) => {
    const img = new Image();
    img.crossOrigin = "anonymous";
    img.onload = () => {
      try {
        const c = document.createElement("canvas");
        // Drawings have no pixels of their own, so they're made large enough to print sharply.
        const k = /^data:image\/svg/i.test(src) ? 3 : 1;
        c.width = (img.naturalWidth || 400) * k;
        c.height = (img.naturalHeight || 300) * k;
        c.getContext("2d")!.drawImage(img, 0, 0, c.width, c.height);
        png.set(src, c.toDataURL("image/png"));
      } catch {
        /* a web picture that doesn't allow copying */
      }
      done();
    };
    img.onerror = () => done();
    img.src = src;
  })));
  const swap = (n: JSONContent): JSONContent => ({
    ...n,
    ...(n.type === "image" && png.get(n.attrs?.src) ? { attrs: { ...n.attrs, src: png.get(n.attrs!.src) } } : {}),
    ...(n.content ? { content: n.content.map(swap) } : {}),
  });
  const hf = (p: DocSettings["headerPicture"]) => (p && png.get(p.src) ? { ...p, src: png.get(p.src)! } : p);
  return { json: swap(doc), doc: { ...settings, headerPicture: hf(settings.headerPicture), footerPicture: hf(settings.footerPicture), firstHeaderPicture: hf(settings.firstHeaderPicture), firstFooterPicture: hf(settings.firstFooterPicture) } };
}

/** Charts and shapes become pictures in formats that have no way to hold them. */
function drawObjects(n: JSONContent): JSONContent {
  const a = n.attrs ?? {};
  if (n.type === "chart" || n.type === "shape") {
    const json = JSON.stringify(a.data);
    const chart = n.type === "chart" ? parseChart(json) : null;
    const src = svgUrl(chart ? chartSvg(chart, a.width, a.height) : shapeSvg(parseShape(json), a.width, a.height));
    return { type: "image", attrs: { src, width: a.width, height: a.height, align: a.align, wrap: a.wrap, alt: a.alt || (chart ? chartAlt(chart) : "") } };
  }
  return n.content ? { ...n, content: n.content.map(drawObjects) } : n;
}

const sizer = (src: string) => imageSizes.get(src);

// ---------- dirty state ----------

export function markDirty(dirty = true) {
  S.dirty = dirty;
  window.api.setDirty(dirty, S.file.name);
  S.refresh();
}

/** Returns false if the user cancelled. */
export async function confirmLoseChanges(): Promise<boolean> {
  if (!S.dirty) return true;
  const choice = await window.api.confirmDiscard();
  if (choice === "cancel") return false;
  if (choice === "save") return saveDocument();
  return true;
}

// ---------- load ----------

export function loadContent(content: string | JSONContent, doc: DocSettings, file: typeof S.file) {
  S.doc = doc;
  S.file = file;
  S.editor.commands.setTrackChanges(false);
  S.editor.commands.clearSearch();
  S.editor.commands.setContent(content, { emitUpdate: false });
  // Typing a fresh document shouldn't be undone back into the previous one.
  const view = S.editor.view;
  const state = view.state;
  S.editor.view.updateState(
    EditorState.create({
      doc: state.doc,
      plugins: state.plugins,
      selection: state.selection,
    }),
  );
  S.editor.commands.focus("start");
  markDirty(false);
}

export async function newDocument(template?: Template) {
  if (!(await confirmLoseChanges())) return;
  const t = template ?? TEMPLATES[0];
  const name = t.id === "blank" ? `Document${++S.untitledCounter}` : `${t.name}`;
  const doc = defaultDocSettings(S.settings.defaultPage, t.id === "blank" ? S.settings.defaultTheme : t.theme);
  doc.author = S.settings.authorName;
  loadContent(t.html(), doc, { path: null, name, format: "docx" });
  if (/data-toc/.test(t.html())) setTimeout(() => S.editor.commands.refreshTableOfContents(), 0);
}

export async function openDocument(path?: string) {
  if (!(await confirmLoseChanges())) return;
  try {
    const file = await window.api.openFile(path);
    if (!file) return;
    const result = await importFile(file);
    const doc = defaultDocSettings(S.settings.defaultPage, S.settings.defaultTheme);
    if (result.page) doc.page = { ...doc.page, ...result.page, margins: { ...doc.page.margins, ...(result.page.margins ?? {}) } };
    if (result.header) doc.header = result.header;
    if (result.footer) {
      doc.footer = result.footer;
      doc.pageNumbers = /\{PAGE\}/.test(result.footer);
    }
    if (result.differentFirst) Object.assign(doc, { differentFirst: true, firstHeader: result.firstHeader, firstFooter: result.firstFooter });
    Object.assign(doc, result.extras);
    if (result.columns) doc.columns = result.columns;
    if (result.theme) doc.custom = result.theme;
    doc.title = file.name.replace(/\.[^.]+$/, "");
    // Templates, macro documents and CSV files open as a new Word document, so Save
    // makes a .docx rather than changing the original.
    const inPlace = file.format !== "csv" && SAVE_IN_PLACE.test(file.name);
    const fileInfo = inPlace
      ? { path: file.path, name: file.name, format: file.format as SaveFormat, lost: result.lost?.length ? result.lost : undefined }
      : { path: null, name: `${doc.title}.docx`, format: "docx" as SaveFormat };
    loadContent(result.html || "<p></p>", doc, fileInfo);
    if (!inPlace) markDirty(true);
    S.refresh();
    window.api.addRecent(file.path);
    if (result.lost?.length) toast(`Opened. This app can't keep everything in this file: ${result.lost.join("; ")}. Your original won't be changed unless you choose to replace it.`, 9000);
    else if (result.warnings.length) toast(`Opened with ${result.warnings.length} formatting note(s); some Word features may look different.`, 4000);
  } catch (err) {
    alertBox("Couldn't open the file", err instanceof Error ? err.message : String(err));
  }
}

// ---------- serialise ----------

export async function serialise(format: SaveFormat, json: JSONContent = S.editor.getJSON(), doc: DocSettings = S.doc): Promise<{ data: string; encoding: "base64" | "utf8" }> {
  if (/^(odt|rtf)$/.test(format)) json = drawObjects(json);
  if (/^(docx|dotx|odt|rtf)$/.test(format)) ({ json, doc } = await officeImages(json, doc));
  await ensureImageSizes(json, doc);
  switch (format) {
    case "docx":
      return { data: await exportDocx(json, doc, sizer), encoding: "base64" };
    case "dotx":
      return { data: await docxToDotx(await exportDocx(json, doc, sizer)), encoding: "base64" };
    case "epub":
      return { data: await exportEpub(htmlFor(json), doc), encoding: "base64" };
    case "odt":
      return { data: await exportOdt(json, doc, sizer), encoding: "base64" };
    case "rtf":
      return { data: exportRtf(json, doc, sizer), encoding: "utf8" };
    case "html":
      return { data: exportHtml(htmlFor(json), doc), encoding: "utf8" };
    case "md":
      return { data: exportMarkdown(htmlFor(json)), encoding: "utf8" };
    case "txt":
      return { data: textFor(json), encoding: "utf8" };
  }
}

function htmlFor(json: JSONContent) {
  const node = S.editor.schema.nodeFromJSON(json);
  const div = document.createElement("div");
  div.append(DOMSerializer.fromSchema(S.editor.schema).serializeFragment(node.content));
  // Footnotes are numbered and listed at the end.
  const refs = div.querySelectorAll<HTMLElement>("sup[data-footnote]");
  if (refs.length) {
    const list = h("ol");
    refs.forEach((r, i) => {
      r.textContent = `[${i + 1}]`;
      list.append(h("li", {}, r.dataset.footnote ?? ""));
    });
    div.append(h("div", { class: "footnotes" }, h("hr"), list));
  }
  return div.innerHTML;
}

function textFor(json: JSONContent) {
  const node = S.editor.schema.nodeFromJSON(json);
  const notes: string[] = [];
  const text = node.textBetween(0, node.content.size, "\n\n", (leaf) => {
    if (leaf.type.name === "equation") return latexToText(leaf.attrs.latex);
    if (leaf.type.name === "chart") return `[${chartAlt(leaf.attrs.data)}]`;
    if (leaf.type.name === "shape") return leaf.attrs.data.text;
    if (leaf.type.name === "footnote") return `[${notes.push(leaf.attrs.text)}]`;
    if (leaf.type.name === "tableOfContents") return ["Contents", ...leaf.attrs.items.map((i: TocItem) => `${"  ".repeat(i.level - 1)}${i.text}${i.page ? ` … ${i.page}` : ""}`)].join("\n");
    return "\n";
  });
  return notes.length ? `${text}\n\n${notes.map((n, i) => `[${i + 1}] ${n}`).join("\n")}\n` : text;
}

// ---------- save / export ----------

/** Makes sure page numbers in the contents table are right before they're written out. */
function layoutNow() {
  layoutPages();
  syncContents();
}

const LOSSY_SAVE: SaveFormat[] = ["md", "txt"];

export async function saveDocument(saveAs = false, format?: SaveFormat): Promise<boolean> {
  const target = format ?? S.file.format;
  let askPath = saveAs || !S.file.path || target !== S.file.format;
  if (!askPath && S.file.lost?.length) {
    const d = openDialog(
      "Keep your original file?",
      [
        h("p", {}, "This document has parts that this app can't keep:"),
        h("ul", { style: "margin:0;padding-left:20px" }, ...S.file.lost.map((x) => h("li", {}, x))),
        h("p", {}, "Save a copy to leave the original as it is."),
      ],
      [{ label: "Cancel", value: "cancel" }, { label: "Replace the original", value: "replace" }, { label: "Save a copy", value: "copy", primary: true }],
      { width: 480 },
    );
    const v = await d.result;
    if (v !== "copy" && v !== "replace") return false;
    askPath = v === "copy";
  }
  layoutNow();
  try {
    const { data, encoding } = await serialise(target);
    const res = await window.api.saveFile({
      path: askPath ? null : S.file.path,
      suggestedName: S.file.name,
      format: target,
      data,
      encoding,
    });
    if (!res) return false;
    S.file = { path: res.path, name: res.name, format: res.format };
    if (!S.doc.title) S.doc.title = res.name.replace(/\.[^.]+$/, "");
    markDirty(false);
    window.api.addRecent(res.path);
    window.api.addVersion(docKey(), snapshot());
    window.api.writeRecovery(null);
    toast(`Saved ${res.name}`);
    if (LOSSY_SAVE.includes(res.format)) toast(`Saved as ${res.format.toUpperCase()}: formatting such as fonts and colours isn't kept in this format.`, 4500);
    return true;
  } catch (err) {
    alertBox("Couldn't save", err instanceof Error ? err.message : String(err));
    return false;
  }
}

export async function exportDocument(format: SaveFormat | "pdf") {
  if (format === "pdf") return exportPdf();
  layoutNow();
  try {
    const { data, encoding } = await serialise(format);
    const res = await window.api.saveFile({ path: null, suggestedName: S.file.name, format, data, encoding });
    if (res) toast(`Exported ${res.name}`);
  } catch (err) {
    alertBox("Couldn't export", err instanceof Error ? err.message : String(err));
  }
}

export function applyPrintCss() {
  let style = document.getElementById("page-css") as HTMLStyleElement | null;
  if (!style) {
    style = document.createElement("style");
    style.id = "page-css";
    document.head.append(style);
  }
  const p = S.doc.page;
  // Headers and footers print in the page margins, with the browser counting the pages.
  const quote = (t: string) => `"${t.replace(/["\\]/g, "\\$&").replace(/\n/g, " ")}"`;
  const content = (text: string) =>
    text.split(/(\{PAGES?\})/).filter(Boolean).map((t) => (t === "{PAGE}" ? "counter(page)" : t === "{PAGES}" ? "counter(pages)" : quote(t))).join(" ") || "none";
  const font = `font: 9pt ${quote(themeOf(S.doc).bodyFont)}, sans-serif; color: #666; white-space: pre;`;
  const box = (kind: "header" | "footer", first: boolean) => {
    const l = hfLayout(S.doc, kind, first);
    const x = l.picture;
    const at = (side: string) => `@${kind === "header" ? "top" : "bottom"}-${side}`;
    // Pictures are drawn as the background of their margin box, which allows a set size.
    const pic = x ? `background: url("${x.src}") no-repeat ${x.align} ${x.top}mm / ${x.width}mm ${x.height}mm;` : "";
    const under = l.textTop !== undefined;
    // Boxes the first page doesn't use are emptied, or they'd show the other pages' text.
    return ["left", "center", "right"].map((side) => {
      const text = l.text && side === l.align, art = !!x && side === x.align;
      if (!text && !art) return first ? `${at(side)} { content: none; }` : "";
      return `${at(side)} { content: ${text ? content(l.text) : '""'}; ${font} ${art ? pic : "background: none;"} ${art && !text ? `width: ${x.width}mm;` : ""} ${text && under ? `min-width: ${x!.width}mm; vertical-align: top; padding-top: ${l.textTop}mm;` : "padding-top: 0; vertical-align: middle;"} text-align: ${side}; }`;
    }).join(" ");
  };
  const boxes = (first: boolean) => `${box("header", first)} ${box("footer", first)}`;
  style.textContent =
    `@page { size: ${p.size} ${p.orientation}; margin: ${p.margins.top}mm ${p.margins.right}mm ${p.margins.bottom}mm ${p.margins.left}mm; ${boxes(false)} }` +
    (S.doc.differentFirst ? ` @page :first { ${boxes(true)} }` : "");
}

function pdfRequest() {
  return {
    suggestedName: S.file.name,
    page: S.doc.page,
    title: S.doc.title,
  };
}

/** Runs fn with the page laid out for print (page size, margins, print-only CSS). */
async function withPrintLayout<T>(fn: () => Promise<T>): Promise<T> {
  layoutNow();
  applyPrintCss();
  document.body.classList.add("printing");
  const pageTitle = document.title;
  document.title = S.doc.title || S.file.name.replace(/\.[^.]+$/, ""); // becomes the PDF's title
  try {
    return await fn();
  } finally {
    document.body.classList.remove("printing");
    document.title = pageTitle;
  }
}

export async function exportPdf() {
  const path = await withPrintLayout(() => window.api.exportPdf(pdfRequest()));
  if (path) toast("PDF exported");
}

/** A PDF of the document exactly as it will print, as a blob: URL for the print preview. */
export async function printPreviewUrl(): Promise<string> {
  const b64 = await withPrintLayout(() => window.api.printPreview(pdfRequest()));
  const bytes = Uint8Array.from(atob(b64), (c) => c.charCodeAt(0));
  return URL.createObjectURL(new Blob([bytes], { type: "application/pdf" }));
}

export interface PrintOptions {
  deviceName?: string;
  copies?: number;
  showDialog?: boolean;
  pages?: string;
}

/** Parses "1-3, 5" into page ranges (0-based, as Electron expects). */
export function parsePageRanges(text: string | undefined): { from: number; to: number }[] | null {
  if (!text || !text.trim()) return [];
  const out: { from: number; to: number }[] = [];
  for (const part of text.split(",")) {
    const m = part.trim().match(/^(\d+)(?:\s*-\s*(\d+))?$/);
    if (!m) return null;
    const a = +m[1], b = m[2] ? +m[2] : a;
    if (a < 1 || b < a) return null;
    out.push({ from: a - 1, to: b - 1 });
  }
  return out;
}

export async function printDocument(opts: PrintOptions = {}) {
  const ranges = parsePageRanges(opts.pages);
  if (ranges === null) {
    alertBox("Print", "Type pages like 1-3, 5 or leave the box empty to print every page.");
    return false;
  }
  const res = await withPrintLayout(() =>
    window.api.print({ page: S.doc.page, deviceName: opts.deviceName, copies: opts.copies, showDialog: opts.showDialog, pageRanges: ranges }),
  );
  if (res.ok) {
    toast(opts.deviceName && !opts.showDialog ? `Sent to ${opts.deviceName}` : "Sent to printer");
    return true;
  }
  if (/cancel/i.test(res.reason)) return false;
  const d = openDialog(
    "Printing didn't work",
    h("p", {}, `Windows reported: ${res.reason}. You can open the document as a PDF instead and print it from there.`),
    [{ label: "Close", value: "close" }, { label: "Open as PDF to print", value: "pdf", primary: true }],
    { width: 460 },
  );
  if ((await d.result) === "pdf") await printViaPdf();
  return false;
}

export async function printViaPdf() {
  try {
    await withPrintLayout(() => window.api.printViaPdf(pdfRequest()));
    toast("Opened in your PDF viewer. Press Ctrl+P there to print.", 4000);
  } catch (err) {
    alertBox("Couldn't open the PDF", err instanceof Error ? err.message : String(err));
  }
}

// ---------- autosave, recovery, versions ----------

export function snapshot() {
  return JSON.stringify({ v: 1, content: S.editor.getJSON(), doc: S.doc, file: S.file, savedAt: new Date().toISOString() });
}

export function restoreSnapshot(json: string, asCopy = false) {
  const snap = JSON.parse(json);
  const file = asCopy ? { path: null, name: `${snap.file?.name ?? "Recovered"} (recovered)`, format: "docx" as SaveFormat } : snap.file;
  loadContent(snap.content, { ...defaultDocSettings(S.settings.defaultPage), ...snap.doc }, file);
  markDirty(true);
}

let recoveryTimer: number | undefined;
let autosaveTimer: number | undefined;

export function scheduleBackgroundSaves() {
  clearTimeout(recoveryTimer);
  recoveryTimer = window.setTimeout(() => {
    if (S.dirty) window.api.writeRecovery(snapshot());
  }, 3000);
  clearTimeout(autosaveTimer);
  if (S.settings.autosave && S.file.path && !S.file.lost?.length && (S.file.format === "docx" || S.file.format === "odt" || S.file.format === "html")) {
    autosaveTimer = window.setTimeout(async () => {
      if (!S.dirty || !S.file.path || S.file.lost?.length) return;
      const { data, encoding } = await serialise(S.file.format);
      await window.api.saveFile({ path: S.file.path, format: S.file.format, data, encoding });
      markDirty(false);
      window.api.writeRecovery(null);
      document.getElementById("autosave-state")!.textContent = "Saved";
    }, 30000);
  }
}

export async function checkRecovery() {
  const json = await window.api.readRecovery();
  if (!json) return;
  let snap: { file?: { name?: string }; savedAt?: string };
  try {
    snap = JSON.parse(json);
  } catch {
    window.api.writeRecovery(null);
    return;
  }
  const d = openDialog(
    "Document Recovery",
    [
      h("p", {}, "A.S.D Wordprocessing closed before your work was saved. A recovered copy is available:"),
      h("p", {}, h("strong", {}, snap.file?.name ?? "Document"), ` — ${snap.savedAt ? new Date(snap.savedAt).toLocaleString("en-GB") : ""}`),
    ],
    [
      { label: "Discard", value: "discard" },
      { label: "Restore", value: "restore", primary: true },
    ],
    { width: 440 },
  );
  const v = await d.result;
  if (v === "restore") restoreSnapshot(json, true);
  if (v === "discard") window.api.writeRecovery(null);
}

export async function showVersionHistory() {
  const versions = await window.api.listVersions(docKey());
  const list = h("div", { class: "version-list" });
  if (!versions.length) list.append(h("p", { class: "muted" }, "No saved versions yet. A version is kept each time you save (up to 50)."));
  let d: ReturnType<typeof openDialog> | null = null;
  for (const v of versions) {
    list.append(
      h(
        "div",
        { class: "version-row" },
        h("span", {}, new Date(v.date).toLocaleString("en-GB", { dateStyle: "medium", timeStyle: "short" })),
        h("span", { class: "muted" }, `${Math.max(1, Math.round(v.size / 1024))} KB`),
        h("button", {
          class: "btn",
          onclick: async () => {
            const json = await window.api.getVersion(docKey(), v.id);
            if (!json) return;
            d?.close();
            if (!(await confirmLoseChanges())) return;
            const snap = JSON.parse(json);
            loadContent(snap.content, { ...S.doc, ...snap.doc }, S.file);
            markDirty(true);
            toast("Version restored. Save to keep it.");
          },
        }, "Restore"),
      ),
    );
  }
  d = openDialog(`Version History — ${S.file.name}`, list, undefined, { width: 480 });
}
