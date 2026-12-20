// Dialogs: page setup, header & footer, document style, word count, options, mail merge, symbols, about.
import readXlsxFile from "read-excel-file/browser";
import type { PageSetup } from "../shared/types";
import { CLAUDE_MODELS } from "../shared/models";
import { S } from "./state";
import { THEMES, themeById } from "./doc/model";
import { h, icon, openDialog, popupMenu, toast, alertBox } from "./ui/dom";
import { markDirty, serialise } from "./docops";
import { fillMergeFields, parseCsv, readability, rowsToMergeData } from "./features/text-tools";
import { updateProviderBadge } from "./panels/ai";
import { TEMPLATES, type Template } from "./features/templates";
import logoLockup from "./assets/logo-lockup.png";

const num = (v: number, step = 0.1) => h("input", { class: "input num", type: "number", step: String(step), min: "0", value: String(v) });

// ---------- Page setup ----------

export const MARGIN_PRESETS: { name: string; mm: PageSetup["margins"] }[] = [
  { name: "Normal", mm: { top: 25.4, right: 25.4, bottom: 25.4, left: 25.4 } },
  { name: "Narrow", mm: { top: 12.7, right: 12.7, bottom: 12.7, left: 12.7 } },
  { name: "Moderate", mm: { top: 25.4, right: 19.1, bottom: 25.4, left: 19.1 } },
  { name: "Wide", mm: { top: 25.4, right: 50.8, bottom: 25.4, left: 50.8 } },
];

export function setPage(patch: Partial<PageSetup>) {
  S.doc.page = { ...S.doc.page, ...patch, margins: { ...S.doc.page.margins, ...(patch.margins ?? {}) } };
  markDirty();
}

export function showPageSetup() {
  const p = S.doc.page;
  const top = num(p.margins.top), right = num(p.margins.right), bottom = num(p.margins.bottom), left = num(p.margins.left);
  const size = h("select", { class: "input" }, ...(["A4", "Letter", "Legal", "A5"] as const).map((s) => h("option", { value: s, selected: s === p.size }, s)));
  const orient = h("select", { class: "input" }, h("option", { value: "portrait", selected: p.orientation === "portrait" }, "Portrait"), h("option", { value: "landscape", selected: p.orientation === "landscape" }, "Landscape"));
  const cols = h("select", { class: "input" }, ...[1, 2, 3].map((c) => h("option", { value: String(c), selected: c === S.doc.columns }, c === 1 ? "One" : c === 2 ? "Two" : "Three")));
  const makeDefault = h("input", { type: "checkbox" });
  openDialog(
    "Page Setup",
    [
      h("div", { class: "pane-sub" }, "Margins (mm)"),
      h("div", { class: "grid2" },
        h("label", { class: "field" }, h("span", {}, "Top"), top), h("label", { class: "field" }, h("span", {}, "Bottom"), bottom),
        h("label", { class: "field" }, h("span", {}, "Left"), left), h("label", { class: "field" }, h("span", {}, "Right"), right)),
      h("div", { class: "grid2" },
        h("label", { class: "field" }, h("span", {}, "Paper size"), size), h("label", { class: "field" }, h("span", {}, "Orientation"), orient),
        h("label", { class: "field" }, h("span", {}, "Columns"), cols)),
      h("label", { class: "check" }, makeDefault, " Use as default for new documents"),
    ],
    [{ label: "Cancel", value: "cancel" }, { label: "OK", value: "ok", primary: true }],
    {
      width: 440,
      onButton: (v) => {
        if (v !== "ok") return true;
        const page: PageSetup = {
          size: size.value as PageSetup["size"],
          orientation: orient.value as PageSetup["orientation"],
          margins: { top: +top.value || 0, right: +right.value || 0, bottom: +bottom.value || 0, left: +left.value || 0 },
        };
        setPage(page);
        S.doc.columns = +cols.value as 1 | 2 | 3;
        if (makeDefault.checked) window.api.setSettings({ defaultPage: page }).then((s) => (S.settings = s));
        return true;
      },
    },
  );
}

// ---------- Header & footer ----------

export function showHeaderFooter() {
  const header = h("input", { class: "input", value: S.doc.header, placeholder: "e.g. Company name — Confidential" });
  const footer = h("input", { class: "input", value: S.doc.footer, placeholder: "e.g. Page {PAGE} of {PAGES}" });
  const pn = h("input", { type: "checkbox", checked: S.doc.pageNumbers });
  openDialog(
    "Header & Footer",
    [
      h("label", { class: "field" }, h("span", {}, "Header"), header),
      h("label", { class: "field" }, h("span", {}, "Footer"), footer),
      h("p", { class: "muted small" }, "Use {PAGE} for the page number and {PAGES} for the total. They appear in Word, PDF, ODT and RTF exports."),
      h("label", { class: "check" }, pn, " Show page numbers (Page X of Y) when the footer is empty"),
    ],
    [{ label: "Cancel", value: "cancel" }, { label: "OK", value: "ok", primary: true }],
    {
      width: 480,
      onButton: (v) => {
        if (v === "ok") {
          S.doc.header = header.value;
          S.doc.footer = footer.value;
          S.doc.pageNumbers = pn.checked;
          markDirty();
        }
        return true;
      },
    },
  );
}

// ---------- Document style (themes) ----------

export function showThemes(anchor?: HTMLElement) {
  const grid = h("div", { class: "theme-grid" });
  let d: ReturnType<typeof openDialog> | null = null;
  for (const t of THEMES) {
    grid.append(
      h("button", { class: "theme-card" + (t.id === S.doc.theme ? " active" : ""), onclick: () => { S.doc.theme = t.id; markDirty(); d?.close(); } },
        h("div", { class: "theme-sample", style: `font-family:'${t.headingFont}';color:${t.headingColor}` }, "Heading"),
        h("div", { class: "theme-body", style: `font-family:'${t.bodyFont}'` }, "The quick brown fox jumps over the lazy dog."),
        h("div", { class: "theme-name" }, t.name)),
    );
  }
  void anchor;
  d = openDialog("Document Style", [h("p", { class: "muted small" }, "Sets the fonts and heading colours for the whole document."), grid], undefined, { width: 620 });
}

// ---------- Table grid ----------

export function insertTableMenu(anchor: HTMLElement) {
  const label = h("div", { class: "grid-label" }, "Insert Table");
  const grid = h("div", { class: "table-grid" });
  for (let r = 1; r <= 8; r++)
    for (let c = 1; c <= 10; c++) {
      const cell = h("div", { class: "tg-cell", "data-r": String(r), "data-c": String(c) });
      cell.addEventListener("mouseenter", () => {
        label.textContent = `${c} × ${r} Table`;
        grid.querySelectorAll<HTMLElement>(".tg-cell").forEach((x) => x.classList.toggle("on", +x.dataset.r! <= r && +x.dataset.c! <= c));
      });
      cell.addEventListener("click", () => {
        document.querySelectorAll(".popup").forEach((p) => p.remove());
        S.editor.chain().focus().insertTable({ rows: r, cols: c, withHeaderRow: true }).run();
      });
      grid.append(cell);
    }
  popupMenu(anchor, [
    label,
    grid,
    "sep",
    { label: "Insert Table…", icon: "Table", run: () => tableDialog() },
  ], { className: "wide" });
}

function tableDialog() {
  const rows = num(3, 1), cols = num(3, 1);
  const header = h("input", { type: "checkbox", checked: true });
  openDialog("Insert Table", [
    h("div", { class: "grid2" }, h("label", { class: "field" }, h("span", {}, "Columns"), cols), h("label", { class: "field" }, h("span", {}, "Rows"), rows)),
    h("label", { class: "check" }, header, " Header row"),
  ], [{ label: "Cancel", value: "cancel" }, { label: "OK", value: "ok", primary: true }], {
    width: 340,
    onButton: (v) => {
      if (v === "ok") S.editor.chain().focus().insertTable({ rows: Math.max(1, +rows.value), cols: Math.max(1, +cols.value), withHeaderRow: header.checked }).run();
      return true;
    },
  });
}

// ---------- Symbols ----------

const SYMBOLS = "£€$¥¢©®™°±×÷≠≈≤≥∞√∑µπΩαβγδ←→↑↓↔⇒•·…–—‘’“”«»§¶†‡‰½¼¾⅓⅔¹²³✓✗★☆♥☎✉☐☑";

export function symbolMenu(anchor: HTMLElement) {
  const grid = h("div", { class: "symbol-grid" });
  for (const ch of SYMBOLS) {
    grid.append(h("button", { class: "sym", onclick: () => { document.querySelectorAll(".popup").forEach((p) => p.remove()); S.editor.chain().focus().insertContent(ch).run(); } }, ch));
  }
  popupMenu(anchor, [grid], { className: "wide" });
}

// ---------- Word count & readability ----------

export function showWordCount() {
  const sel = S.editor.state.selection;
  const text = sel.empty ? S.editor.getText({ blockSeparator: "\n" }) : S.editor.state.doc.textBetween(sel.from, sel.to, "\n", "\n");
  const r = readability(text);
  const row = (k: string, v: string | number) => h("tr", {}, h("td", {}, k), h("td", { class: "num-cell" }, String(v)));
  openDialog(sel.empty ? "Word Count" : "Word Count (selection)", [
    h("table", { class: "stats" },
      row("Pages (approx.)", document.getElementById("st-pages")?.dataset.pages ?? "1"),
      row("Words", r.words.toLocaleString("en-GB")),
      row("Characters (no spaces)", r.characters.toLocaleString("en-GB")),
      row("Characters (with spaces)", text.length.toLocaleString("en-GB")),
      row("Paragraphs", r.paragraphs),
      row("Sentences", r.sentences),
      row("Reading time", `${r.readingMinutes} min`)),
    h("div", { class: "pane-sub" }, "Readability"),
    h("table", { class: "stats" },
      row("Flesch Reading Ease", `${r.readingEase} (${r.label})`),
      row("Flesch–Kincaid Grade", r.gradeLevel),
      row("Words per sentence", (r.words / Math.max(1, r.sentences)).toFixed(1))),
    h("p", { class: "muted small" }, "Reading ease: 60–70 is plain English; higher is easier."),
  ], undefined, { width: 380 });
}

// ---------- Options ----------

export async function showOptions(section: "general" | "ai" = "general") {
  const s = S.settings;
  const author = h("input", { class: "input", value: s.authorName, placeholder: "Used for comments and tracked changes" });
  const autosave = h("input", { type: "checkbox", checked: s.autosave });
  const dark = h("input", { type: "checkbox", checked: s.darkMode });
  const spell = h("select", { class: "input" }, ...[["en-GB", "English (UK)"], ["en-US", "English (US)"], ["fr", "French"], ["de", "German"], ["es", "Spanish"]].map(([v, l]) => h("option", { value: v, selected: v === s.spellcheckLanguage }, l)));
  const theme = h("select", { class: "input" }, ...THEMES.map((t) => h("option", { value: t.id, selected: t.id === s.defaultTheme }, t.name)));

  const provider = h("select", { class: "input" }, h("option", { value: "anthropic", selected: s.ai.provider === "anthropic" }, "Claude (Anthropic API, online)"), h("option", { value: "ollama", selected: s.ai.provider === "ollama" }, "Ollama (local model on this PC)"));
  const model = h("select", { class: "input" }, ...CLAUDE_MODELS.map((m) => h("option", { value: m.id, selected: m.id === s.ai.anthropicModel }, m.label)));
  const key = h("input", { class: "input", type: "password", placeholder: s.ai.hasApiKey ? "•••••••• (saved — type to replace)" : "sk-ant-…" });
  const clearKey = h("button", { class: "btn", onclick: async () => { S.settings = await window.api.setApiKey(null); key.placeholder = "sk-ant-…"; toast("API key removed"); } }, "Remove key");
  const ollamaUrl = h("input", { class: "input", value: s.ai.ollamaUrl });
  const ollamaModel = h("select", { class: "input" }, h("option", { value: s.ai.ollamaModel }, s.ai.ollamaModel || "(choose)"));
  const refresh = h("button", { class: "btn", onclick: async () => {
    try {
      const models = await window.api.listOllamaModels(ollamaUrl.value);
      ollamaModel.innerHTML = "";
      for (const m of models) ollamaModel.append(h("option", { value: m, selected: m === s.ai.ollamaModel }, m));
      if (!models.length) ollamaModel.append(h("option", { value: "" }, "(no models installed)"));
    } catch {
      toast("Couldn't reach Ollama at that address.");
    }
  } }, "Find models");

  const claudeBox = h("div", {},
    h("label", { class: "field" }, h("span", {}, "Model"), model),
    h("label", { class: "field" }, h("span", {}, "Anthropic API key"), h("div", { class: "row gap" }, key, clearKey)),
    h("p", { class: "muted small" }, "Get a key at console.anthropic.com. It's stored encrypted on this PC with Windows data protection and only used to talk to Anthropic."));
  const ollamaBox = h("div", {},
    h("label", { class: "field" }, h("span", {}, "Ollama address"), ollamaUrl),
    h("label", { class: "field" }, h("span", {}, "Model"), h("div", { class: "row gap" }, ollamaModel, refresh)),
    h("p", { class: "muted small" }, "Runs fully offline. Install Ollama and a model (for example llama3.2) first."));
  const sync = () => {
    claudeBox.style.display = provider.value === "anthropic" ? "" : "none";
    ollamaBox.style.display = provider.value === "ollama" ? "" : "none";
  };
  provider.addEventListener("change", sync);
  sync();

  const general = h("div", { class: "opt-section" },
    h("div", { class: "pane-sub" }, "General"),
    h("label", { class: "field" }, h("span", {}, "Your name"), author),
    h("label", { class: "field" }, h("span", {}, "Spelling language"), spell),
    h("label", { class: "field" }, h("span", {}, "Default document style"), theme),
    h("label", { class: "check" }, autosave, " AutoSave every 30 seconds (documents already saved as .docx, .odt or .html)"),
    h("label", { class: "check" }, dark, " Dark mode"));
  const ai = h("div", { class: "opt-section" }, h("div", { class: "pane-sub" }, "AI Assistant"), h("label", { class: "field" }, h("span", {}, "Provider"), provider), claudeBox, ollamaBox);

  const d = openDialog("Options", section === "ai" ? [ai, general] : [general, ai], [{ label: "Cancel", value: "cancel" }, { label: "Save", value: "ok", primary: true }], { width: 540 });
  if ((await d.result) !== "ok") return;
  if (key.value.trim()) {
    try {
      S.settings = await window.api.setApiKey(key.value.trim());
    } catch (err) {
      alertBox("Couldn't save the key", err instanceof Error ? err.message : String(err));
    }
  }
  S.settings = await window.api.setSettings({
    authorName: author.value.trim(),
    autosave: autosave.checked,
    darkMode: dark.checked,
    spellcheckLanguage: spell.value,
    defaultTheme: theme.value,
    ai: { provider: provider.value as "anthropic" | "ollama", anthropicModel: model.value, ollamaUrl: ollamaUrl.value.trim(), ollamaModel: ollamaModel.value },
  });
  updateProviderBadge();
  S.refresh();
  toast("Options saved");
}

// ---------- Templates gallery ----------

export function templateGallery(onPick: (t: Template) => void): HTMLElement {
  const wrap = h("div", { class: "tpl-grid" });
  for (const t of TEMPLATES) {
    const th = themeById(t.theme);
    const preview = h("div", { class: "tpl-preview", style: `font-family:'${th.bodyFont}'` });
    preview.innerHTML = t.html();
    wrap.append(h("button", { class: "tpl-card", onclick: () => onPick(t) }, h("div", { class: "tpl-thumb" }, preview), h("div", { class: "tpl-name" }, t.name), h("div", { class: "muted small" }, t.description)));
  }
  return wrap;
}

// ---------- Mail merge ----------

function b64ToBytes(b64: string) {
  const bin = atob(b64);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}

export async function selectRecipients() {
  const file = await window.api.pickDataFile();
  if (!file) return;
  try {
    let rows: unknown[][];
    if (/\.xlsx$/i.test(file.name)) {
      const blob = new Blob([b64ToBytes(file.data)]);
      const sheets = await readXlsxFile(blob);
      rows = Array.isArray(sheets[0]?.data) ? (sheets[0].data as unknown[][]) : (sheets as unknown as unknown[][]);
    } else {
      rows = parseCsv(new TextDecoder().decode(b64ToBytes(file.data)));
    }
    S.merge = rowsToMergeData(rows);
    S.mergePreview = -1;
    toast(`Loaded ${S.merge.records.length} recipient${S.merge.records.length === 1 ? "" : "s"} with fields: ${S.merge.fields.join(", ")}`, 5000);
    S.refresh();
  } catch (err) {
    alertBox("Couldn't read the recipient list", err instanceof Error ? err.message : String(err));
  }
}

export function insertMergeField(anchor: HTMLElement) {
  if (!S.merge) {
    toast("Choose Select Recipients first to load a CSV or Excel file.");
    return;
  }
  popupMenu(anchor, S.merge.fields.map((f) => ({ label: f, icon: "Braces", run: () => S.editor.chain().focus().insertContent(`{{${f}}}`).run() })));
}

let previewBackup: unknown = null;

export function previewMerge(step: number) {
  if (!S.merge?.records.length) {
    toast("Choose Select Recipients first.");
    return;
  }
  if (S.mergePreview < 0) previewBackup = S.editor.getJSON();
  const n = S.merge.records.length;
  S.mergePreview = step === 0 ? -1 : ((Math.max(0, S.mergePreview) + (S.mergePreview < 0 ? 0 : step)) % n + n) % n;
  if (S.mergePreview < 0) {
    if (previewBackup) S.editor.commands.setContent(previewBackup as never, { emitUpdate: false });
    previewBackup = null;
  } else {
    const filled = fillJson(previewBackup as never, S.merge.records[S.mergePreview]);
    S.editor.commands.setContent(filled, { emitUpdate: false });
  }
  S.editor.setEditable(S.mergePreview < 0);
  S.refresh();
}

function fillJson<T>(json: T, rec: Record<string, string>): T {
  return JSON.parse(JSON.stringify(json), (k, v) => (k === "text" && typeof v === "string" ? fillMergeFields(v, rec) : v));
}

export async function finishMerge(format: "docx" | "pdf-docs") {
  if (!S.merge?.records.length) {
    toast("Choose Select Recipients first.");
    return;
  }
  if (S.mergePreview >= 0) previewMerge(0);
  const base = S.editor.getJSON();
  // One document with every letter on its own page.
  const content = S.merge.records.flatMap((rec, i) => [
    ...(i > 0 ? [{ type: "pageBreak" }] : []),
    ...((fillJson(base, rec).content ?? []) as never[]),
  ]);
  const merged = { type: "doc", content };
  void format;
  const { data, encoding } = await serialise("docx", merged);
  const res = await window.api.saveFile({ path: null, suggestedName: `${S.file.name.replace(/\.[^.]+$/, "")} - merged`, format: "docx", data, encoding });
  if (res) toast(`Merged ${S.merge.records.length} letters into ${res.name}`);
}

// ---------- About & shortcuts ----------

export function showAbout() {
  openDialog("About", [
    h("img", { class: "about-logo", src: logoLockup, alt: "A.S.D Wordprocessing" }),
    h("p", { class: "muted", style: "text-align:center" }, `Version ${__APP_VERSION__}`),
    h("p", {}, "A word processor for Windows with Word (.docx) support, templates, mail merge, track changes, comments and an AI writing assistant."),
    h("p", { class: "muted small" }, "Copyright © 2026 Alastair Duncan. Built with Electron and TipTap. Word is a trademark of Microsoft; this app is not affiliated with Microsoft."),
  ], undefined, { width: 460 });
}

export function showShortcuts() {
  const rows: [string, string][] = [
    ["Ctrl+N / Ctrl+O / Ctrl+S", "New / Open / Save"], ["F12", "Save As"], ["Ctrl+P", "Print"],
    ["Ctrl+B / I / U", "Bold / Italic / Underline"], ["Ctrl+Shift+> / <", "Grow / shrink font"],
    ["Ctrl+L / E / R / J", "Align left / centre / right / justify"], ["Ctrl+Alt+1…3", "Heading 1–3"], ["Ctrl+Shift+N", "Normal style"],
    ["Ctrl+F", "Navigation search"], ["Ctrl+H", "Replace"], ["Ctrl+K", "Insert link"], ["Ctrl+Enter", "Page break"],
    ["Ctrl+Alt+M", "New comment"], ["Ctrl+Shift+E", "Track changes on/off"], ["Shift+F7", "Thesaurus"], ["F7", "Grammar check"],
    ["Ctrl+J", "AI Assistant"], ["Ctrl+Shift+P", "Command palette"], ["Ctrl+Shift+F", "Focus mode"], ["Ctrl+= / Ctrl+- / Ctrl+0", "Zoom"],
  ];
  openDialog("Keyboard Shortcuts", h("table", { class: "stats" }, ...rows.map(([k, v]) => h("tr", {}, h("td", {}, h("kbd", {}, k)), h("td", {}, v)))), undefined, { width: 480 });
}

export { icon };
