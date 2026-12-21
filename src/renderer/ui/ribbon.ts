// The ribbon: tabs, groups and controls laid out the way Word users expect.
import { S } from "../state";
import { COMMANDS, FONT_SIZES, currentFontSize, run } from "../commands";
import { h, icon, popupMenu } from "./dom";
import { blockStyle, themeOf, type StyleKey } from "../doc/model";
import { firstFont } from "../io/style-utils";
import { MARGIN_PRESETS } from "../dialogs";

type Control = HTMLElement;

function cmdButton(id: string, size: "big" | "small" | "tiny" = "small", label?: string): Control {
  const c = COMMANDS.get(id);
  if (!c) throw new Error(id);
  const text = label ?? c.label;
  const tip = `${c.label}${c.shortcut ? ` (${c.shortcut})` : ""}`;
  const btn = h(
    "button",
    { class: `rb rb-${size}`, "data-cmd": id, title: tip, "aria-label": c.label, onclick: (ev: MouseEvent) => run(id, ev.currentTarget as HTMLElement) },
    icon(c.icon ?? "Square", size === "big" ? 26 : 16),
    size === "tiny" ? null : h("span", { class: "rb-label" }, text),
  );
  return btn;
}

function dropButton(label: string, ico: string, onOpen: (anchor: HTMLElement) => void, size: "big" | "small" = "big", title?: string): Control {
  const btn: HTMLButtonElement = h(
    "button",
    { class: `rb rb-${size} rb-drop`, title: title ?? label, onclick: () => onOpen(btn) },
    icon(ico, size === "big" ? 26 : 16),
    h("span", { class: "rb-label" }, label, icon("ChevronDown", 10)),
  );
  return btn;
}

function group(name: string, ...controls: (Control | Control[])[]): HTMLElement {
  return h("div", { class: "rb-group" }, h("div", { class: "rb-group-body" }, ...controls.flat()), h("div", { class: "rb-group-name" }, name));
}

function stack(...controls: Control[]): HTMLElement {
  return h("div", { class: "rb-stack" }, ...controls);
}

function row(...controls: Control[]): HTMLElement {
  return h("div", { class: "rb-row" }, ...controls);
}

// ---------- font controls ----------

const COMMON_FONTS = [
  "Aptos", "Arial", "Arial Black", "Bahnschrift", "Book Antiqua", "Calibri", "Calibri Light", "Cambria", "Candara", "Century Gothic",
  "Comic Sans MS", "Consolas", "Constantia", "Corbel", "Courier New", "Franklin Gothic Medium", "Garamond", "Georgia", "Gill Sans MT",
  "Impact", "Lucida Console", "Lucida Sans Unicode", "Palatino Linotype", "Rockwell", "Segoe Print", "Segoe Script", "Segoe UI",
  "Sitka Text", "Tahoma", "Times New Roman", "Trebuchet MS", "Verdana",
];

let fontList: string[] = COMMON_FONTS;

export async function loadSystemFonts() {
  try {
    if (!window.queryLocalFonts) return;
    const fonts = await window.queryLocalFonts();
    const families = [...new Set(fonts.map((f) => f.family))].sort((a, b) => a.localeCompare(b));
    if (families.length) fontList = families;
  } catch {
    /* permission refused: keep the common list */
  }
}

/**
 * An editable drop-down like Word's font boxes: type a value, or open the list
 * with the arrow (or Alt+Down) and pick one. Filters as you type.
 */
function comboBox(opts: {
  id: string;
  className: string;
  title: string;
  items: () => string[];
  renderItem?: (value: string) => HTMLElement | string;
  onPick: (value: string) => void;
}): HTMLElement {
  const input = h("input", { class: `rb-input ${opts.className}`, id: opts.id, title: opts.title, spellcheck: false, autocomplete: "off" }) as HTMLInputElement;
  const list = h("div", { class: "combo-list", role: "listbox" });
  const arrow = h("button", { class: "combo-arrow", title: opts.title, tabindex: "-1" }, icon("ChevronDown", 12));
  const wrap = h("div", { class: `rb-combo ${opts.className}-combo` }, input, arrow);
  let open = false;
  let active = -1;
  let shown: string[] = [];
  let typed = false;

  const render = (filter: string) => {
    const all = opts.items();
    const f = filter.trim().toLowerCase();
    shown = f && typed
      ? [...all.filter((v) => v.toLowerCase().startsWith(f)), ...all.filter((v) => !v.toLowerCase().startsWith(f) && v.toLowerCase().includes(f))]
      : all;
    list.innerHTML = "";
    shown.forEach((v, i) => {
      const item = h("div", { class: "combo-item", role: "option", "data-i": String(i) }, opts.renderItem ? opts.renderItem(v) : v);
      item.addEventListener("mousedown", (e) => {
        e.preventDefault();
        pick(v);
      });
      list.append(item);
    });
    if (!shown.length) list.append(h("div", { class: "combo-empty" }, "No matches"));
    const cur = input.value.trim().toLowerCase();
    active = typed ? (shown.length ? 0 : -1) : shown.findIndex((v) => v.toLowerCase() === cur);
    highlight();
  };
  const highlight = () => {
    list.querySelectorAll(".combo-item").forEach((el, i) => el.classList.toggle("active", i === active));
    (list.children[active] as HTMLElement | undefined)?.scrollIntoView({ block: "nearest" });
  };
  const show = () => {
    if (!open) {
      document.querySelectorAll(".combo-list").forEach((l) => l.remove());
      const r = wrap.getBoundingClientRect();
      Object.assign(list.style, { left: `${r.left}px`, top: `${r.bottom + 1}px`, minWidth: `${Math.max(r.width, opts.className === "font-family" ? 240 : 60)}px` });
      document.body.append(list);
      open = true;
    }
    render(input.value);
    // Centre the current value in the list the first time it opens.
    (list.children[active] as HTMLElement | undefined)?.scrollIntoView({ block: "center" });
  };
  const hide = () => {
    list.remove();
    open = false;
    typed = false;
  };
  const pick = (v: string) => {
    input.value = v;
    hide();
    opts.onPick(v);
  };

  arrow.addEventListener("mousedown", (e) => {
    e.preventDefault();
    if (open) hide();
    else {
      typed = false;
      input.focus();
      input.select();
      show();
    }
  });
  input.addEventListener("mousedown", () => {
    if (!open) setTimeout(() => { typed = false; show(); }, 0);
  });
  input.addEventListener("focus", () => input.select());
  input.addEventListener("blur", () => setTimeout(hide, 120));
  input.addEventListener("input", () => {
    typed = true;
    if (!open) show();
    else render(input.value);
  });
  input.addEventListener("keydown", (e) => {
    if (e.key === "ArrowDown" || e.key === "ArrowUp") {
      e.preventDefault();
      if (!open) {
        show();
        return;
      }
      if (!shown.length) return;
      active = e.key === "ArrowDown" ? Math.min(shown.length - 1, active + 1) : Math.max(0, active - 1);
      highlight();
      input.value = shown[active];
      input.select();
    } else if (e.key === "Enter") {
      e.preventDefault();
      const v = open && active >= 0 && typed ? shown[active] : input.value.trim();
      if (v) pick(v);
      else hide();
    } else if (e.key === "Escape") {
      e.preventDefault();
      hide();
      S.editor.commands.focus();
    } else if (e.key === "Tab") {
      hide();
    }
  });
  window.addEventListener("resize", hide);
  return wrap;
}

function fontFamilyBox(): HTMLElement {
  return comboBox({
    id: "font-family",
    className: "font-family",
    title: "Font",
    items: () => fontList,
    renderItem: (v) => h("span", { style: `font-family:"${v.replace(/"/g, "")}", "Segoe UI", sans-serif;font-size:14px` }, v),
    onPick: (v) => S.editor.chain().focus().setFontFamily(/\s/.test(v) ? `"${v}"` : v).run(),
  });
}

function fontSizeBox(): HTMLElement {
  return comboBox({
    id: "font-size",
    className: "font-size",
    title: "Font size",
    items: () => FONT_SIZES.map(String),
    onPick: (raw) => {
      const v = parseFloat(raw);
      if (v > 0 && v < 1600) S.editor.chain().focus().setFontSize(`${v}pt`).run();
      else S.editor.commands.focus();
    },
  });
}

const PALETTE = [
  "#000000", "#434343", "#666666", "#999999", "#cccccc", "#ffffff",
  "#c00000", "#ff0000", "#ffc000", "#ffff00", "#92d050", "#00b050",
  "#00b0f0", "#0070c0", "#002060", "#7030a0", "#a5a5a5", "#ed7d31",
];
const HIGHLIGHTS = ["#ffff00", "#00ff00", "#00ffff", "#ff00ff", "#0000ff", "#ff0000", "#000080", "#008080", "#008000", "#800080", "#800000", "#808000", "#808080", "#c0c0c0"];

function colorSplit(kind: "text" | "highlight"): HTMLElement {
  let last = kind === "text" ? "#c00000" : "#ffff00";
  const bar = h("span", { class: "color-bar", style: `background:${last}` });
  const apply = (c: string | null) => {
    if (c) {
      last = c;
      bar.style.background = c;
    }
    const ch = S.editor.chain().focus();
    if (kind === "text") (c ? ch.setColor(c) : ch.unsetColor()).run();
    else (c ? ch.setHighlight({ color: c }) : ch.unsetHighlight()).run();
  };
  const main = h("button", { class: "rb rb-tiny", title: kind === "text" ? "Font colour" : "Text highlight colour", onclick: () => apply(last) },
    h("span", { class: "color-ico" }, icon(kind === "text" ? "Baseline" : "Highlighter", 16), bar));
  const arrow: HTMLButtonElement = h("button", { class: "rb rb-arrow", title: "More colours", onclick: () => {
    const sw = h("div", { class: "swatches" }, ...(kind === "text" ? PALETTE : HIGHLIGHTS).map((c) => h("button", { class: "swatch", style: `background:${c}`, title: c, onclick: () => { document.querySelectorAll(".popup").forEach((p) => p.remove()); apply(c); } })));
    const custom = h("input", { type: "color", value: last, onchange: (e: Event) => { document.querySelectorAll(".popup").forEach((p) => p.remove()); apply((e.target as HTMLInputElement).value); } });
    popupMenu(arrow, [
      sw,
      "sep",
      { label: kind === "text" ? "Automatic" : "No colour", icon: "Ban", run: () => apply(null) },
      h("label", { class: "popup-item" }, icon("Palette", 16), h("span", { class: "popup-label" }, "More colours…"), custom),
    ], { className: "wide" });
  } }, icon("ChevronDown", 10));
  return h("div", { class: "rb-split" }, main, arrow);
}

const SHADES = ["#f2f2f2", "#d9d9d9", "#dbe7f6", "#b4cdec", "#1f5aa6", "#e2f0d9", "#c5e0b3", "#fff2cc", "#ffe599", "#fbe4d5", "#f7caac", "#e4dcf5"];

function shadingButton(): HTMLElement {
  return dropButton("Shading", "PaintBucket", (a) => {
    const set = (c: string | null) => S.editor.chain().focus().setCellAttribute("background", c).run();
    const close = () => document.querySelectorAll(".popup").forEach((p) => p.remove());
    popupMenu(a, [
      h("div", { class: "swatches" }, ...SHADES.map((c) => h("button", { class: "swatch", style: `background:${c}`, title: c, onclick: () => { close(); set(c); } }))),
      "sep",
      { label: "No colour", icon: "Ban", run: () => set(null) },
      h("label", { class: "popup-item" }, icon("Palette", 16), h("span", { class: "popup-label" }, "More colours…"), h("input", { type: "color", value: "#dbe7f6", onchange: (e: Event) => { close(); set((e.target as HTMLInputElement).value); } })),
    ], { className: "wide" });
  });
}

function lineSpacingButton(): HTMLElement {
  const btn: HTMLButtonElement = h("button", { class: "rb rb-tiny rb-drop-tiny", title: "Line spacing", onclick: () =>
    popupMenu(btn, [
      { label: "1.0", run: () => run("para.spacing.1") },
      { label: "1.15", run: () => run("para.spacing.115") },
      { label: "1.5", run: () => run("para.spacing.15") },
      { label: "2.0", run: () => run("para.spacing.2") },
      "sep",
      { label: "Paragraph settings…", icon: "Pilcrow", run: () => run("para.dialog") },
    ]) }, icon("ArrowUpDown", 16), icon("ChevronDown", 10));
  return btn;
}

// ---------- styles gallery ----------

function stylesGallery(): HTMLElement {
  const styles: { id: string; label: string; css: string }[] = [
    { id: "style.normal", label: "Normal", css: "" },
    { id: "style.h1", label: "Heading 1", css: "font-size:15px;font-weight:600;color:var(--hcolor)" },
    { id: "style.h2", label: "Heading 2", css: "font-size:13.5px;font-weight:600;color:var(--hcolor)" },
    { id: "style.h3", label: "Heading 3", css: "font-size:12.5px;font-weight:600;color:var(--hcolor)" },
    { id: "style.title", label: "Title", css: "font-size:17px;color:var(--hcolor)" },
    { id: "style.subtitle", label: "Subtitle", css: "font-size:13px;color:#777" },
    { id: "para.quote", label: "Quote", css: "font-style:italic;color:#555" },
    { id: "style.h4", label: "Heading 4", css: "font-size:12px;font-weight:600;color:var(--hcolor)" },
  ];
  return h("div", { class: "styles-gallery", id: "styles-gallery" },
    ...styles.map((s) => h("button", { class: "style-tile", "data-cmd": s.id, onclick: () => run(s.id), title: COMMANDS.get(s.id)?.shortcut ? `${s.label} (${COMMANDS.get(s.id)!.shortcut})` : s.label },
      h("span", { class: "style-sample", style: s.css }, "AaBbCc"), h("span", { class: "style-name" }, s.label))));
}

// ---------- tabs ----------

export interface Tab {
  id: string;
  label: string;
  build: () => HTMLElement[];
  contextual?: () => boolean;
}

export const TABS: Tab[] = [
  {
    id: "home",
    label: "Home",
    build: () => [
      group("Clipboard", cmdButton("edit.paste", "big"), stack(cmdButton("edit.cut"), cmdButton("edit.copy"), cmdButton("edit.painter"))),
      group("Font",
        stack(
          row(fontFamilyBox(), fontSizeBox(), cmdButton("fmt.grow", "tiny"), cmdButton("fmt.shrink", "tiny"), cmdButton("fmt.clear", "tiny")),
          row(cmdButton("fmt.bold", "tiny"), cmdButton("fmt.italic", "tiny"), cmdButton("fmt.underline", "tiny"), cmdButton("fmt.strike", "tiny"),
            cmdButton("fmt.sub", "tiny"), cmdButton("fmt.sup", "tiny"), colorSplit("highlight"), colorSplit("text")),
        )),
      group("Paragraph",
        stack(
          row(cmdButton("para.bullets", "tiny"), cmdButton("para.numbers", "tiny"), cmdButton("para.outdent", "tiny"), cmdButton("para.indent", "tiny"), cmdButton("para.marks", "tiny")),
          row(cmdButton("para.left", "tiny"), cmdButton("para.center", "tiny"), cmdButton("para.right", "tiny"), cmdButton("para.justify", "tiny"), lineSpacingButton()),
        )),
      group("Styles", stylesGallery()),
      group("Editing", stack(cmdButton("edit.find"), cmdButton("edit.replace"), cmdButton("edit.selectAll"))),
      group("AI", cmdButton("ai.pane", "big", "AI Assistant"),
        dropButton("Rewrite", "Wand2", (a) => import("../panels/ai").then((m) => m.aiQuickMenu(a)))),
    ],
  },
  {
    id: "insert",
    label: "Insert",
    build: () => [
      group("Pages", cmdButton("ins.pageBreak", "big", "Page Break")),
      group("Tables", dropButton("Table", "Table", (a) => run("ins.table", a))),
      group("Illustrations", cmdButton("ins.image", "big", "Pictures"), dropButton("Shapes", "Shapes", (a) => run("ins.shapes", a)), cmdButton("ins.chart", "big", "Chart"),
        dropButton("Wrap Text", "WrapText", (a) => import("../panels/objects").then((m) => m.wrapMenu(a))), stack(cmdButton("ins.altText"), cmdButton("ins.editObject"))),
      group("Links", cmdButton("ins.link", "big", "Link")),
      group("Comments", cmdButton("rev.comment", "big", "Comment")),
      group("Header & Footer", cmdButton("ins.headerFooter", "big", "Header & Footer"), cmdButton("ins.pageNumbers", "big", "Page Number")),
      group("Symbols", cmdButton("ins.equation", "big", "Equation")),
      group("Text", stack(cmdButton("ins.date"), cmdButton("ins.hr"), dropButton("Symbol", "Omega", (a) => run("ins.symbol", a), "small"))),
    ],
  },
  {
    id: "design",
    label: "Design",
    build: () => [
      group("Document Formatting", cmdButton("style.theme", "big", "Styles"), themeStrip()),
      group("Page Background", cmdButton("view.dark", "big", "Dark Page")),
    ],
  },
  {
    id: "layout",
    label: "Layout",
    build: () => [
      group("Page Setup",
        dropButton("Margins", "Ruler", (a) => popupMenu(a, [
          ...MARGIN_PRESETS.map((p) => ({ label: p.name, hint: `${p.mm.top}/${p.mm.left} mm`, run: () => run(`layout.margins.${p.name.toLowerCase()}`), checked: JSON.stringify(p.mm) === JSON.stringify(S.doc.page.margins) })),
          "sep",
          { label: "Custom Margins…", icon: "Settings2", run: () => run("layout.setup") },
        ])),
        dropButton("Orientation", "RectangleVertical", (a) => popupMenu(a, [
          { label: "Portrait", icon: "RectangleVertical", run: () => run("layout.portrait"), checked: S.doc.page.orientation === "portrait" },
          { label: "Landscape", icon: "RectangleHorizontal", run: () => run("layout.landscape"), checked: S.doc.page.orientation === "landscape" },
        ])),
        dropButton("Size", "FileText", (a) => popupMenu(a, (["A4", "Letter", "Legal", "A5"] as const).map((s) => ({ label: s, run: () => run(`layout.size.${s}`), checked: S.doc.page.size === s })))),
        dropButton("Columns", "Columns2", (a) => popupMenu(a, [1, 2, 3].map((n) => ({ label: ["One", "Two", "Three"][n - 1], icon: COMMANDS.get(`layout.cols${n}`)!.icon, run: () => run(`layout.cols${n}`), checked: S.doc.columns === n })))),
        cmdButton("ins.pageBreak", "big", "Breaks"),
        cmdButton("layout.setup", "big", "Page Setup")),
      group("Paragraph", stack(cmdButton("para.indent"), cmdButton("para.outdent"), lineSpacingButton()), cmdButton("para.dialog", "big", "Paragraph"), cmdButton("para.breakBefore", "big", "New Page Before")),
    ],
  },
  {
    id: "references",
    label: "References",
    build: () => [
      group("Table of Contents", cmdButton("ins.toc", "big", "Table of Contents"), cmdButton("ins.tocUpdate", "big", "Update Table")),
      group("Footnotes", cmdButton("ins.footnote", "big", "Insert Footnote"), cmdButton("ins.footnoteEdit", "big", "Edit Footnote")),
    ],
  },
  {
    id: "mailings",
    label: "Mailings",
    build: () => [
      group("Start Mail Merge", cmdButton("mail.template", "big", "Start Letter"), cmdButton("mail.recipients", "big", "Select Recipients")),
      group("Write & Insert Fields", dropButton("Insert Merge Field", "Braces", (a) => run("mail.field", a))),
      group("Preview Results", cmdButton("mail.preview", "big", "Preview Results"), stack(cmdButton("mail.prev", "small", "Previous"), cmdButton("mail.next", "small", "Next"), h("span", { class: "merge-pos", id: "merge-pos" }))),
      group("Finish", cmdButton("mail.finish", "big", "Finish & Merge")),
    ],
  },
  {
    id: "review",
    label: "Review",
    build: () => [
      group("Proofing", cmdButton("rev.grammar", "big", "Editor"), stack(cmdButton("rev.thesaurus"), cmdButton("rev.wordCount", "small", "Word Count"))),
      group("AI", dropButton("Rewrite", "Wand2", (a) => import("../panels/ai").then((m) => m.aiQuickMenu(a)))),
      group("Comments", cmdButton("rev.comment", "big", "New Comment"), stack(cmdButton("rev.deleteComment", "small", "Delete"), cmdButton("rev.showComments", "small", "Show Comments"))),
      group("Tracking", cmdButton("rev.track", "big", "Track Changes")),
      group("Changes", cmdButton("rev.accept", "big", "Accept"), cmdButton("rev.reject", "big", "Reject"), stack(cmdButton("rev.prev", "small", "Previous"), cmdButton("rev.next", "small", "Next"), cmdButton("rev.acceptAll", "small", "Accept All"), cmdButton("rev.rejectAll", "small", "Reject All"))),
    ],
  },
  {
    id: "view",
    label: "View",
    build: () => [
      group("Immersive", cmdButton("view.focus", "big", "Focus"), cmdButton("view.fullscreen", "big", "Full Screen")),
      group("Show", stack(cmdButton("view.nav"), cmdButton("rev.showComments", "small", "Comments"), cmdButton("para.marks", "small", "Formatting Marks"))),
      group("Zoom", cmdButton("view.zoom100", "big", "100%"), stack(cmdButton("view.zoomIn"), cmdButton("view.zoomOut"), cmdButton("view.pageWidth"))),
      group("Appearance", cmdButton("view.dark", "big", "Dark Mode")),
      group("Commands", cmdButton("view.palette", "big", "Command Palette"), cmdButton("help.shortcuts", "big", "Shortcuts"), cmdButton("help.updates", "big", "Check for Updates")),
    ],
  },
  {
    id: "ai",
    label: "AI",
    build: () => [
      group("Assistant", cmdButton("ai.pane", "big", "AI Assistant"), cmdButton("ai.draft", "big", "Draft")),
      group("Rewrite", stack(cmdButton("ai.improve", "small", "Improve"), cmdButton("ai.grammar", "small", "Fix Grammar"), cmdButton("ai.simplify", "small", "Simplify")),
        stack(cmdButton("ai.shorter", "small", "Shorter"), cmdButton("ai.longer", "small", "Longer"), cmdButton("ai.continue", "small", "Continue"))),
      group("Tone", stack(cmdButton("ai.formal", "small", "Formal"), cmdButton("ai.friendly", "small", "Friendly"))),
      group("Create", cmdButton("ai.summarise", "big", "Summarise"), cmdButton("ai.bullets-letter", "big", "Notes → Letter")),
      group("Proofing", cmdButton("ai.check", "big", "Grammar Check"), cmdButton("rev.thesaurus", "big", "Thesaurus")),
      group("Settings", cmdButton("ai.settings", "big", "AI Settings")),
    ],
  },
  {
    id: "table",
    label: "Table",
    contextual: () => S.editor?.isActive("table") ?? false,
    build: () => [
      group("Rows & Columns", stack(cmdButton("tbl.rowAbove"), cmdButton("tbl.rowBelow")), stack(cmdButton("tbl.colLeft"), cmdButton("tbl.colRight"))),
      group("Delete", stack(cmdButton("tbl.delRow"), cmdButton("tbl.delCol"), cmdButton("tbl.delete"))),
      group("Merge", cmdButton("tbl.merge", "big"), cmdButton("tbl.split", "big")),
      group("Style", cmdButton("tbl.header", "big", "Header Row"), cmdButton("tbl.borders", "big", "Borders"), shadingButton()),
    ],
  },
];

function themeStrip(): HTMLElement {
  const strip = h("div", { class: "theme-strip", id: "theme-strip" });
  import("../doc/model").then(({ THEMES }) => {
    for (const t of THEMES) {
      strip.append(h("button", { class: "theme-mini", "data-theme": t.id, title: t.name, onclick: () => { S.doc.theme = t.id; delete S.doc.custom; import("../docops").then((m) => m.markDirty()); } },
        h("span", { style: `font-family:'${t.headingFont}';color:${t.headingColor};font-weight:600` }, "Title"),
        h("span", { style: `font-family:'${t.bodyFont}'` }, t.name)));
    }
  });
  return strip;
}

// ---------- build & update ----------

let activeTab = "home";
const panels = new Map<string, HTMLElement>();

export function buildRibbon(container: HTMLElement, onFile: () => void) {
  const tabsBar = h("div", { class: "rb-tabs", role: "tablist" });
  tabsBar.append(h("button", { class: "rb-tab file-tab", onclick: onFile }, "File"));
  for (const t of TABS) {
    tabsBar.append(h("button", { class: `rb-tab${t.contextual ? " contextual" : ""}`, role: "tab", "data-tab": t.id, onclick: () => selectTab(t.id) }, t.label));
  }
  tabsBar.append(h("span", { class: "flex" }),
    h("button", { class: "rb-collapse", title: "Collapse the ribbon", onclick: () => { document.body.classList.toggle("ribbon-collapsed"); S.refresh(); } }, icon("ChevronUp", 14)));
  const body = h("div", { class: "rb-body" });
  for (const t of TABS) {
    const p = h("div", { class: "rb-panel", "data-panel": t.id, role: "tabpanel" }, ...t.build());
    panels.set(t.id, p);
    body.append(p);
  }
  container.append(tabsBar, body);
  selectTab("home");
}

export function selectTab(id: string) {
  activeTab = id;
  document.body.classList.remove("ribbon-peek");
  if (document.body.classList.contains("ribbon-collapsed")) document.body.classList.add("ribbon-peek");
  document.querySelectorAll<HTMLElement>(".rb-tab[data-tab]").forEach((b) => b.classList.toggle("active", b.dataset.tab === id));
  panels.forEach((p, k) => p.classList.toggle("active", k === id));
}

export function updateRibbon() {
  const ed = S.editor;
  if (!ed) return;
  document.querySelectorAll<HTMLElement>("[data-cmd]").forEach((el) => {
    const c = COMMANDS.get(el.dataset.cmd!);
    if (!c) return;
    el.classList.toggle("active", !!c.active?.());
    if (c.enabled) (el as HTMLButtonElement).disabled = !c.enabled();
  });
  // Contextual tabs
  for (const t of TABS) {
    if (!t.contextual) continue;
    const show = t.contextual();
    const tabBtn = document.querySelector<HTMLElement>(`.rb-tab[data-tab="${t.id}"]`)!;
    tabBtn.style.display = show ? "" : "none";
    if (!show && activeTab === t.id) selectTab("home");
  }
  // Font boxes
  const fam = document.getElementById("font-family") as HTMLInputElement | null;
  if (fam && document.activeElement !== fam) {
    const theme = themeOf(S.doc);
    const key = (ed.isActive("heading") ? `h${ed.getAttributes("heading").level}` : ed.getAttributes("paragraph").styleName) as StyleKey | null;
    const f = firstFont(ed.getAttributes("textStyle").fontFamily);
    fam.value = f ?? (key ? blockStyle(theme, key).font : theme.bodyFont);
  }
  const size = document.getElementById("font-size") as HTMLInputElement | null;
  if (size && document.activeElement !== size) size.value = String(Math.round(currentFontSize() * 2) / 2);
  document.querySelectorAll<HTMLElement>(".theme-mini").forEach((b) => b.classList.toggle("active", !S.doc.custom && b.dataset.theme === S.doc.theme));
  const mp = document.getElementById("merge-pos");
  if (mp) mp.textContent = S.merge ? (S.mergePreview >= 0 ? `Record ${S.mergePreview + 1} of ${S.merge.records.length}` : `${S.merge.records.length} recipients`) : "";
}
