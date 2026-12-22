// Dialogs: page setup, header & footer, document style, word count, options, mail merge, symbols, about.
import readXlsxFile from "read-excel-file/browser";
import type { PageSetup } from "../shared/types";
import { PROVIDERS, providerById, type ModelInfo } from "../shared/providers";
import { S } from "./state";
import { THEMES, themeById, type HfPicture, type Side } from "./doc/model";
import type { ParagraphFormat } from "./editor/format";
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

// ---------- Paragraph ----------

export function showParagraph() {
  const ed = S.editor;
  const a = { ...ed.getAttributes("paragraph"), ...ed.getAttributes("heading") } as Partial<ParagraphFormat> & { textAlign?: string };
  const cm = (pt: number | null | undefined) => (pt ? String(Math.round((pt / 28.3465) * 100) / 100) : "0");
  const toPt = (v: string) => Math.round((parseFloat(v) || 0) * 28.3465 * 100) / 100 || null;
  const box = (value: string, step: string, placeholder = "") => h("input", { class: "input num", type: "number", step, value, placeholder });
  const pick = (value: string, options: [string, string][]) => h("select", { class: "input" }, ...options.map(([v, l]) => h("option", { value: v, selected: v === value }, l)));
  const alignSel = pick(a.textAlign ?? "left", [["left", "Left"], ["center", "Centred"], ["right", "Right"], ["justify", "Justified"]]);
  const left = box(cm(a.indentLeft), "0.1"), right = box(cm(a.indentRight), "0.1");
  const f = a.firstLine ?? 0;
  const special = pick(f > 0 ? "first" : f < 0 ? "hang" : "", [["", "(none)"], ["first", "First line"], ["hang", "Hanging"]]);
  const by = box(cm(Math.abs(f)), "0.1");
  special.addEventListener("change", () => { if (special.value && !+by.value) by.value = "1.27"; });
  const before = box(a.spaceBefore == null ? "" : String(a.spaceBefore), "1", "Style"), after = box(a.spaceAfter == null ? "" : String(a.spaceAfter), "1", "Style");
  const ls = String(a.lineSpacing ?? "");
  const line = pick(ls, [["", "As the style"], ["1", "Single"], ["1.15", "1.15"], ["1.5", "1.5 lines"], ["2", "Double"], ["3", "Triple"], ...(ls && !["1", "1.15", "1.5", "2", "3"].includes(ls) ? [[ls, ls] as [string, string]] : [])]);
  const brk = h("input", { type: "checkbox", checked: !!a.pageBreakBefore });
  const field = (label: string, el: HTMLElement) => h("label", { class: "field" }, h("span", {}, label), el);
  openDialog("Paragraph", [
    h("div", { class: "grid2" }, field("Alignment", alignSel), field("Line spacing", line)),
    h("div", { class: "pane-sub" }, "Indentation (cm)"),
    h("div", { class: "grid2" }, field("Left", left), field("Right", right), field("Special", special), field("By", by)),
    h("div", { class: "pane-sub" }, "Spacing (points)"),
    h("div", { class: "grid2" }, field("Before", before), field("After", after)),
    h("label", { class: "check" }, brk, " Start on a new page"),
  ], [{ label: "Cancel", value: "cancel" }, { label: "OK", value: "ok", primary: true }], {
    width: 420,
    onButton: (v) => {
      if (v !== "ok") return true;
      const amount = toPt(by.value);
      const pts = (x: string) => (x.trim() === "" ? null : Math.max(0, +x));
      ed.chain().focus().setTextAlign(alignSel.value).setParagraphFormat({
        indentLeft: toPt(left.value), indentRight: toPt(right.value),
        firstLine: !special.value || !amount ? null : special.value === "hang" ? -amount : amount,
        spaceBefore: pts(before.value), spaceAfter: pts(after.value), lineSpacing: line.value || null, pageBreakBefore: brk.checked,
      }).run();
      return true;
    },
  });
}

// ---------- Header & footer ----------

export function showHeaderFooter() {
  const header = h("input", { class: "input", value: S.doc.header, placeholder: "e.g. Company name — Confidential" });
  const footer = h("input", { class: "input", value: S.doc.footer, placeholder: "e.g. Page {PAGE} of {PAGES}" });
  const pn = h("input", { type: "checkbox", checked: S.doc.pageNumbers });
  const diff = h("input", { type: "checkbox", checked: !!S.doc.differentFirst });
  const h1 = h("input", { class: "input", value: S.doc.firstHeader ?? "", placeholder: "Empty" });
  const f1 = h("input", { class: "input", value: S.doc.firstFooter ?? "", placeholder: "Empty" });
  const firstBox = h("div", { class: "grid2" }, h("label", { class: "field" }, h("span", {}, "First page header"), h1), h("label", { class: "field" }, h("span", {}, "First page footer"), f1));
  const sides = (v: Side = "center") => h("select", { class: "input", "aria-label": "Position" }, ...(["left", "center", "right"] as const).map((x) => h("option", { value: x, selected: x === v }, { left: "Left", center: "Centre", right: "Right" }[x])));
  const headSide = sides(S.doc.headerAlign), footSide = sides(S.doc.footerAlign);
  /** Choosing, sizing and placing a header or footer picture. */
  const picture = (now?: HfPicture) => {
    let pic = now && { ...now };
    const box = h("div", { class: "hf-pic" });
    const draw = () => {
      box.replaceChildren(h("button", { class: "btn small", type: "button", onclick: async () => {
        const f = await window.api.pickImage();
        if (!f) return;
        const size = await new Promise<[number, number]>((done) => {
          const im = new Image();
          im.onload = () => done([im.naturalWidth || 200, im.naturalHeight || 100]);
          im.onerror = () => done([200, 100]);
          im.src = f.dataUrl;
        });
        // Starts at 15 mm tall, a usual size for a logo.
        const height = Math.min(size[1], 57);
        pic = { src: f.dataUrl, height, width: Math.round((size[0] / size[1]) * height), align: pic?.align ?? "left" };
        draw();
      } }, pic ? "Change picture…" : "Add a picture or logo…"));
      if (!pic) return;
      const cur = pic;
      const side = sides(cur.align);
      side.addEventListener("change", () => (cur.align = side.value as Side));
      const wide = h("input", { class: "input", type: "number", min: "5", max: "250", step: "1", value: String(Math.round((cur.width * 25.4) / 96)), "aria-label": "Width in millimetres", style: "width:70px" });
      wide.addEventListener("input", () => {
        const w = (Math.min(250, Math.max(5, +wide.value || 5)) * 96) / 25.4;
        cur.height = Math.round((cur.height / cur.width) * w);
        cur.width = Math.round(w);
      });
      box.prepend(h("img", { src: cur.src, alt: "" }));
      box.append(side, wide, "mm wide", h("button", { class: "btn small", type: "button", onclick: () => { pic = undefined; draw(); } }, "Remove"));
    };
    draw();
    return { box, get: () => pic };
  };
  const pics = { header: picture(S.doc.headerPicture), footer: picture(S.doc.footerPicture), first: picture(S.doc.firstHeaderPicture), firstFoot: picture(S.doc.firstFooterPicture) };
  firstBox.append(pics.first.box, pics.firstFoot.box);
  const showFirst = () => firstBox.classList.toggle("hidden", !diff.checked);
  diff.addEventListener("change", showFirst);
  showFirst();
  openDialog(
    "Header & Footer",
    [
      h("div", { class: "hf-row" }, h("label", { class: "field" }, h("span", {}, "Header"), header), headSide),
      pics.header.box,
      h("div", { class: "hf-row" }, h("label", { class: "field" }, h("span", {}, "Footer"), footer), footSide),
      pics.footer.box,
      h("p", { class: "muted small" }, "Use {PAGE} for the page number and {PAGES} for the total. They show on every page, in print and in Word, PDF, ODT and RTF files."),
      h("label", { class: "check" }, pn, " Show page numbers (Page X of Y) when the footer is empty"),
      h("label", { class: "check" }, diff, " Different first page"),
      firstBox,
    ],
    [{ label: "Cancel", value: "cancel" }, { label: "OK", value: "ok", primary: true }],
    {
      width: 540,
      onButton: (v) => {
        if (v === "ok") {
          S.doc.header = header.value;
          S.doc.footer = footer.value;
          S.doc.pageNumbers = pn.checked;
          S.doc.differentFirst = diff.checked;
          S.doc.firstHeader = h1.value;
          S.doc.firstFooter = f1.value;
          const sideOf = (el: HTMLSelectElement) => (el.value === "center" ? undefined : (el.value as Side));
          S.doc.headerAlign = sideOf(headSide);
          S.doc.footerAlign = sideOf(footSide);
          S.doc.headerPicture = pics.header.get();
          S.doc.footerPicture = pics.footer.get();
          S.doc.firstHeaderPicture = pics.first.get();
          S.doc.firstFooterPicture = pics.firstFoot.get();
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
      h("button", { class: "theme-card" + (!S.doc.custom && t.id === S.doc.theme ? " active" : ""), onclick: () => { S.doc.theme = t.id; delete S.doc.custom; markDirty(); d?.close(); } },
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

  const aiUi = aiSettingsSection();
  const general = h("div", { class: "opt-section" },
    h("div", { class: "pane-sub" }, "General"),
    h("label", { class: "field" }, h("span", {}, "Your name"), author),
    h("label", { class: "field" }, h("span", {}, "Spelling language"), spell),
    h("label", { class: "field" }, h("span", {}, "Default document style"), theme),
    h("label", { class: "check" }, autosave, " AutoSave every 30 seconds (documents already saved as .docx, .odt or .html)"),
    h("label", { class: "check" }, dark, " Dark mode"));
  const ai = aiUi.el;

  const d = openDialog("Options", section === "ai" ? [ai, general] : [general, ai], [{ label: "Cancel", value: "cancel" }, { label: "Save", value: "ok", primary: true }], { width: 540 });
  if ((await d.result) !== "ok") return;
  await aiUi.save();
  S.settings = await window.api.setSettings({
    authorName: author.value.trim(),
    autosave: autosave.checked,
    darkMode: dark.checked,
    spellcheckLanguage: spell.value,
    defaultTheme: theme.value,
  });
  updateProviderBadge();
  S.refresh();
  toast("Options saved");
}

// ---------- AI settings ----------

function aiSettingsSection(): { el: HTMLElement; save: () => Promise<void> } {
  const s = S.settings.ai;
  const models: Record<string, string> = { ...s.models };
  const urls: Record<string, string> = { ...s.urls };
  const pendingKeys: Record<string, string | null> = {};
  const loaded: Record<string, ModelInfo[]> = {};
  let freeOnly = s.freeOnly;
  let current = providerById(s.provider).id;

  const opt = (p: (typeof PROVIDERS)[number]) => h("option", { value: p.id, selected: p.id === current }, p.label + (s.keys[p.id] ? "  ✓" : ""));
  const provider = h("select", { class: "input" },
    h("optgroup", { label: "Free options" }, ...PROVIDERS.filter((p) => p.free).map(opt)),
    h("optgroup", { label: "Paid" }, ...PROVIDERS.filter((p) => !p.free).map(opt))) as HTMLSelectElement;
  const box = h("div", { class: "ai-prov-box" });

  const saveKeyNow = async (id: string) => {
    if (id in pendingKeys) {
      S.settings = await window.api.setApiKey(id, pendingKeys[id]);
      delete pendingKeys[id];
    }
  };

  const render = () => {
    const p = providerById(current);
    box.innerHTML = "";
    const hasKey = S.settings.ai.keys[p.id];
    box.append(h("p", { class: "muted small ai-cost" }, p.free ? h("span", { class: "badge-free" }, "FREE") : null, " ", p.cost));

    if (p.editableUrl) {
      const url = h("input", { class: "input", value: urls[p.id] ?? p.baseUrl, placeholder: "https://…/v1" }) as HTMLInputElement;
      url.addEventListener("input", () => (urls[p.id] = url.value.trim()));
      box.append(h("label", { class: "field" }, h("span", {}, "Address"), url));
    }

    if (p.needsKey || p.id === "custom") {
      const key = h("input", { class: "input", type: "password", autocomplete: "off", placeholder: hasKey ? "•••••••• saved (type to replace)" : p.keyPlaceholder ?? "API key" }) as HTMLInputElement;
      key.addEventListener("input", () => (pendingKeys[p.id] = key.value.trim() || null));
      const remove = h("button", { class: "btn", onclick: async () => { pendingKeys[p.id] = null; await saveKeyNow(p.id); toast("Key removed"); render(); } }, "Remove");
      box.append(h("label", { class: "field" }, h("span", {}, "API key"), h("div", { class: "row gap" }, key, hasKey ? remove : null)));
      if (p.keyUrl) box.append(h("p", { class: "muted small" }, h("a", { href: "#", onclick: (e: Event) => { e.preventDefault(); window.api.openExternal(p.keyUrl!); } }, `Get a ${p.free ? "free " : ""}key ↗`), " Keys are stored encrypted on this PC and only sent to that service."));
    }

    // Model picker: a list (suggested, or loaded from the service) plus a box for any model name.
    const list = loaded[p.id] ?? p.suggested;
    const sel = h("select", { class: "input" }) as HTMLSelectElement;
    const fillSelect = () => {
      sel.innerHTML = "";
      const shown = freeOnly && p.id === "openrouter" ? list.filter((m) => m.free) : list;
      if (!shown.length) sel.append(h("option", { value: "" }, p.id === "ollama" ? "(no models downloaded yet)" : "(press Load models)"));
      for (const m of shown) sel.append(h("option", { value: m.id, selected: m.id === models[p.id] }, (m.free && p.id === "openrouter" ? "🆓 " : "") + (m.label && m.label !== m.id ? `${m.label}  ·  ${m.id}` : m.id)));
      if (models[p.id] && !shown.some((m) => m.id === models[p.id])) sel.prepend(h("option", { value: models[p.id], selected: true }, models[p.id]));
    };
    fillSelect();
    const custom = h("input", { class: "input", placeholder: "Or type any model name", value: "" }) as HTMLInputElement;
    sel.addEventListener("change", () => { models[p.id] = sel.value; custom.value = ""; });
    custom.addEventListener("input", () => { if (custom.value.trim()) models[p.id] = custom.value.trim(); else models[p.id] = sel.value; });
    const status = h("span", { class: "muted small" });
    const load = h("button", { class: "btn", onclick: async () => {
      status.textContent = "Loading…";
      try {
        await saveKeyNow(p.id);
        loaded[p.id] = await window.api.listModels(p.id, { url: urls[p.id], freeOnly });
        status.textContent = `${loaded[p.id].length} models`;
        render();
      } catch (err) {
        status.textContent = "";
        alertBox("Couldn't load models", (err instanceof Error ? err.message : String(err)).replace(/^Error invoking remote method '[^']+': (\w*Error: )?/, ""));
      }
    } }, icon("RefreshCw", 14), " Load models");
    box.append(h("label", { class: "field" }, h("span", {}, "Model"), sel), h("div", { class: "row gap", style: "margin:-4px 0 8px" }, custom, load), status);
    if (p.id === "openrouter") {
      const fo = h("input", { type: "checkbox", checked: freeOnly }) as HTMLInputElement;
      fo.addEventListener("change", () => { freeOnly = fo.checked; fillSelect(); });
      box.append(h("label", { class: "check" }, fo, " Free models only"));
    }

    if (p.id === "ollama") {
      const dl = h("select", { class: "input" }, ...p.suggested.map((m) => h("option", { value: m.id }, m.label ?? m.id))) as HTMLSelectElement;
      const bar = h("div", { class: "dl-bar" }, h("span"));
      const dlStatus = h("div", { class: "muted small" });
      const go = h("button", { class: "btn", onclick: async () => {
        const model = dl.value;
        go.setAttribute("disabled", "");
        bar.classList.add("on");
        const off = window.api.onOllamaPull((pr) => {
          if (pr.model !== model) return;
          dlStatus.textContent = pr.progress != null && pr.progress < 1 ? `${pr.status} ${Math.round(pr.progress * 100)}%` : pr.status;
          (bar.firstElementChild as HTMLElement).style.width = `${Math.round((pr.progress ?? 0) * 100)}%`;
        });
        try {
          await window.api.pullOllamaModel(model, urls.ollama);
          models.ollama = model;
          toast(`${model} is ready to use`);
          loaded.ollama = await window.api.listModels("ollama", { url: urls.ollama });
          render();
        } catch (err) {
          dlStatus.textContent = "";
          alertBox("Download failed", (err instanceof Error ? err.message : String(err)).replace(/^Error invoking remote method '[^']+': (\w*Error: )?/, ""));
        } finally {
          off();
          go.removeAttribute("disabled");
        }
      } }, icon("Download", 14), " Download");
      box.append(h("div", { class: "pane-sub", style: "margin-top:12px" }, "Download a free model"), h("div", { class: "row gap" }, dl, go), bar, dlStatus);
    }
    if (p.note) box.append(h("p", { class: "muted small" }, p.note));
  };
  provider.addEventListener("change", () => { current = provider.value; render(); });
  render();

  const el = h("div", { class: "opt-section" }, h("div", { class: "pane-sub" }, "AI Assistant"), h("label", { class: "field" }, h("span", {}, "Provider"), provider), box);
  const save = async () => {
    for (const id of Object.keys(pendingKeys)) {
      try {
        await saveKeyNow(id);
      } catch (err) {
        alertBox("Couldn't save the key", err instanceof Error ? err.message : String(err));
      }
    }
    S.settings = await window.api.setSettings({ ai: { provider: current, models, urls, freeOnly } });
  };
  return { el, save };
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
    h("p", { class: "muted", style: "text-align:center" }, `Version ${__APP_VERSION__}  ·  `,
      h("a", { href: "#", onclick: (e: Event) => { e.preventDefault(); import("./features/updates").then((m) => m.checkForUpdatesNow()); } }, "Check for updates")),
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
