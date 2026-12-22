// Every action in the app, used by the ribbon, the keyboard shortcuts and the command palette.
import { S } from "./state";
import { trackKey } from "./editor/extensions";
import * as ops from "./docops";
import * as dlg from "./dialogs";
import * as ai from "./panels/ai";
import * as proof from "./panels/proof";
import * as objects from "./panels/objects";
import * as panes from "./panels/panes";
import { prompt, toast } from "./ui/dom";
import { toPoints } from "./io/style-utils";
import { INDENT_STEP } from "./editor/format";
import { headingsWithPages } from "./layout";
import { blockStyle, themeOf, type StyleKey } from "./doc/model";

export interface Command {
  id: string;
  label: string;
  icon?: string;
  group: string;
  shortcut?: string;
  run: (anchor?: HTMLElement) => unknown;
  active?: () => boolean;
  enabled?: () => boolean;
  /** Hidden from the command palette. */
  hidden?: boolean;
}

const e = () => S.editor;
const chain = () => S.editor.chain().focus();

export const FONT_SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];

export function currentFontSize(): number {
  const pt = toPoints(e().getAttributes("textStyle").fontSize);
  if (pt) return pt;
  const h = e().getAttributes("heading").level as number | undefined;
  const theme = themeOf(S.doc);
  const key = (e().isActive("heading") && h ? `h${h}` : e().getAttributes("paragraph").styleName) as StyleKey | null;
  return key ? blockStyle(theme, key).size : theme.bodySize;
}

function stepFont(dir: 1 | -1) {
  const cur = currentFontSize();
  const next = dir > 0 ? FONT_SIZES.find((s) => s > cur) ?? cur + 2 : [...FONT_SIZES].reverse().find((s) => s < cur) ?? Math.max(1, cur - 1);
  chain().setFontSize(`${next}pt`).run();
}

let painter: { marks: { type: string; attrs: Record<string, unknown> }[] } | null = null;

function formatPainter() {
  if (painter) {
    painter = null;
    S.refresh();
    return;
  }
  painter = { marks: e().state.selection.$from.marks().map((m) => ({ type: m.type.name, attrs: m.attrs })) };
  toast("Format Painter: select the text to format.");
  const once = () => {
    if (!painter) return;
    if (e().state.selection.empty) return;
    const p = painter;
    painter = null;
    let c = chain().unsetAllMarks();
    for (const m of p.marks) if (!["comment", "insertion", "deletion", "link"].includes(m.type)) c = c.setMark(m.type, m.attrs);
    c.run();
    e().off("selectionUpdate", wait);
    S.refresh();
  };
  const wait = () => setTimeout(once, 0);
  document.addEventListener("mouseup", wait, { once: true });
}

async function insertLink() {
  const prev = e().getAttributes("link").href ?? "";
  const url = await prompt("Insert Link", "Address (web page or email)", prev, "https://");
  if (url === null) return;
  if (!url.trim()) {
    chain().extendMarkRange("link").unsetLink().run();
    return;
  }
  const href = /^(https?:|mailto:)/i.test(url) ? url.trim() : url.includes("@") ? `mailto:${url.trim()}` : `https://${url.trim()}`;
  if (e().state.selection.empty) chain().insertContent({ type: "text", text: url.trim(), marks: [{ type: "link", attrs: { href } }] }).run();
  else chain().extendMarkRange("link").setLink({ href }).run();
}

const OBJ = ["image", "chart", "shape"];
const objectActive = () => OBJ.some((t) => e().isActive(t));

async function insertImage() {
  const img = await window.api.pickImage();
  if (img) chain().setImage({ src: img.dataUrl, alt: img.name }).run();
}

function lineSpacing(v: string) {
  chain().setParagraphFormat({ lineSpacing: v }).run();
}

/** Lists change level; other paragraphs move by half an inch, as in Word. */
function indent(dir: 1 | -1) {
  if (e().isActive("listItem")) (dir > 0 ? chain().sinkListItem("listItem") : chain().liftListItem("listItem")).run();
  else chain().changeIndent(dir * INDENT_STEP).run();
}

function align(v: "left" | "center" | "right" | "justify") {
  if (objectActive()) chain().setImageAlign(v === "justify" ? "left" : v).run();
  else chain().setTextAlign(v).run();
}
const aligned = (v: string) => (objectActive() ? (e().getAttributes(OBJ.find((t) => e().isActive(t))!).align ?? "left") === v : e().isActive({ textAlign: v }));

const namedStyle = (name: "title" | "subtitle" | null) => chain().setParagraph().setParagraphFormat({ styleName: name }).run();

const trackOn = () => trackKey.getState(e().state)?.on ?? false;

function gotoChange(dir: 1 | -1) {
  const sel = e().state.selection.from;
  const hits: number[] = [];
  e().state.doc.descendants((n, pos) => {
    if (n.isText && n.marks.some((m) => m.type.name === "insertion" || m.type.name === "deletion")) hits.push(pos);
  });
  const target = dir > 0 ? hits.find((p) => p > sel) ?? hits[0] : [...hits].reverse().find((p) => p < sel - 1) ?? hits[hits.length - 1];
  if (target === undefined) toast("No tracked changes.");
  else chain().setTextSelection(target + 1).scrollIntoView().run();
}

export function setZoom(z: number) {
  S.zoom = Math.min(5, Math.max(0.25, Math.round(z * 100) / 100));
  S.refresh();
}

export function setDark(on: boolean) {
  window.api.setSettings({ darkMode: on }).then((s) => {
    S.settings = s;
    S.refresh();
  });
}

export function toggleFocus(on?: boolean) {
  S.focusMode = on ?? !S.focusMode;
  document.body.classList.toggle("focus-mode", S.focusMode);
  if (S.focusMode) toast("Focus mode — press Esc or Ctrl+Shift+F to exit");
  S.refresh();
}

const C: Command[] = [
  // File
  { id: "file.new", label: "New blank document", icon: "FilePlus", group: "File", shortcut: "Ctrl+N", run: () => ops.newDocument() },
  { id: "file.open", label: "Open…", icon: "FolderOpen", group: "File", shortcut: "Ctrl+O", run: () => ops.openDocument() },
  { id: "file.save", label: "Save", icon: "Save", group: "File", shortcut: "Ctrl+S", run: () => ops.saveDocument() },
  { id: "file.saveAs", label: "Save As…", icon: "Save", group: "File", shortcut: "F12", run: () => ops.saveDocument(true, "docx") },
  { id: "file.print", label: "Print…", icon: "Printer", group: "File", shortcut: "Ctrl+P", run: () => import("./ui/backstage").then((m) => m.openBackstage("print")) },
  { id: "file.pdf", label: "Export as PDF…", icon: "FileDown", group: "File", run: () => ops.exportPdf() },
  { id: "file.export.docx", label: "Export as Word (.docx)…", icon: "FileOutput", group: "File", run: () => ops.exportDocument("docx") },
  { id: "file.export.dotx", label: "Export as Word template (.dotx)…", icon: "FileOutput", group: "File", run: () => ops.exportDocument("dotx") },
  { id: "file.export.epub", label: "Export as e-book (.epub)…", icon: "BookOpen", group: "File", run: () => ops.exportDocument("epub") },
  { id: "file.export.odt", label: "Export as OpenDocument (.odt)…", icon: "FileOutput", group: "File", run: () => ops.exportDocument("odt") },
  { id: "file.export.rtf", label: "Export as Rich Text (.rtf)…", icon: "FileOutput", group: "File", run: () => ops.exportDocument("rtf") },
  { id: "file.export.html", label: "Export as Web Page (.html)…", icon: "FileOutput", group: "File", run: () => ops.exportDocument("html") },
  { id: "file.export.md", label: "Export as Markdown (.md)…", icon: "FileOutput", group: "File", run: () => ops.exportDocument("md") },
  { id: "file.export.txt", label: "Export as Plain Text (.txt)…", icon: "FileOutput", group: "File", run: () => ops.exportDocument("txt") },
  { id: "file.versions", label: "Version History", icon: "History", group: "File", run: () => ops.showVersionHistory() },
  { id: "file.options", label: "Options", icon: "Settings", group: "File", run: () => dlg.showOptions() },

  // Clipboard
  { id: "edit.undo", label: "Undo", icon: "Undo2", group: "Edit", shortcut: "Ctrl+Z", run: () => chain().undo().run(), enabled: () => e().can().undo() },
  { id: "edit.redo", label: "Redo", icon: "Redo2", group: "Edit", shortcut: "Ctrl+Y", run: () => chain().redo().run(), enabled: () => e().can().redo() },
  { id: "edit.cut", label: "Cut", icon: "Scissors", group: "Edit", shortcut: "Ctrl+X", run: () => { e().commands.focus(); document.execCommand("cut"); } },
  { id: "edit.copy", label: "Copy", icon: "Copy", group: "Edit", shortcut: "Ctrl+C", run: () => { e().commands.focus(); document.execCommand("copy"); } },
  { id: "edit.paste", label: "Paste", icon: "ClipboardPaste", group: "Edit", shortcut: "Ctrl+V", run: async () => {
    e().commands.focus();
    try {
      const items = await navigator.clipboard.read();
      for (const it of items) {
        if (it.types.includes("text/html")) return chain().insertContent(await (await it.getType("text/html")).text()).run();
        if (it.types.includes("text/plain")) return chain().insertContent(await (await it.getType("text/plain")).text()).run();
      }
    } catch {
      toast("Use Ctrl+V to paste.");
    }
  } },
  { id: "edit.pastePlain", label: "Paste as plain text", icon: "ClipboardPaste", group: "Edit", shortcut: "Ctrl+Shift+V", run: async () => {
    const t = await navigator.clipboard.readText().catch(() => "");
    if (t) chain().insertContent(t.split(/\r?\n/).map((l) => ({ type: "paragraph", content: l ? [{ type: "text", text: l }] : [] }))).run();
  } },
  { id: "edit.painter", label: "Format Painter", icon: "Paintbrush", group: "Edit", run: formatPainter, active: () => !!painter },
  { id: "edit.selectAll", label: "Select All", icon: "TextSelect", group: "Edit", shortcut: "Ctrl+A", run: () => chain().selectAll().run() },
  { id: "edit.find", label: "Find", icon: "Search", group: "Edit", shortcut: "Ctrl+F", run: () => panes.toggleNavPane(true, true) },
  { id: "edit.replace", label: "Replace…", icon: "Replace", group: "Edit", shortcut: "Ctrl+H", run: () => panes.showReplaceDialog() },

  // Font
  { id: "fmt.bold", label: "Bold", icon: "Bold", group: "Format", shortcut: "Ctrl+B", run: () => chain().toggleBold().run(), active: () => e().isActive("bold") },
  { id: "fmt.italic", label: "Italic", icon: "Italic", group: "Format", shortcut: "Ctrl+I", run: () => chain().toggleItalic().run(), active: () => e().isActive("italic") },
  { id: "fmt.underline", label: "Underline", icon: "Underline", group: "Format", shortcut: "Ctrl+U", run: () => chain().toggleUnderline().run(), active: () => e().isActive("underline") },
  { id: "fmt.strike", label: "Strikethrough", icon: "Strikethrough", group: "Format", run: () => chain().toggleStrike().run(), active: () => e().isActive("strike") },
  { id: "fmt.sub", label: "Subscript", icon: "Subscript", group: "Format", shortcut: "Ctrl+=", run: () => chain().toggleSubscript().run(), active: () => e().isActive("subscript") },
  { id: "fmt.sup", label: "Superscript", icon: "Superscript", group: "Format", shortcut: "Ctrl+Shift+=", run: () => chain().toggleSuperscript().run(), active: () => e().isActive("superscript") },
  { id: "fmt.grow", label: "Increase font size", icon: "AArrowUp", group: "Format", shortcut: "Ctrl+Shift+>", run: () => stepFont(1) },
  { id: "fmt.shrink", label: "Decrease font size", icon: "AArrowDown", group: "Format", shortcut: "Ctrl+Shift+<", run: () => stepFont(-1) },
  { id: "fmt.clear", label: "Clear all formatting", icon: "RemoveFormatting", group: "Format", run: () => chain().unsetAllMarks().clearNodes().run() },
  { id: "fmt.code", label: "Inline code", icon: "Code", group: "Format", run: () => chain().toggleCode().run(), active: () => e().isActive("code") },

  // Paragraph
  { id: "para.bullets", label: "Bullets", icon: "List", group: "Paragraph", run: () => chain().toggleBulletList().run(), active: () => e().isActive("bulletList") },
  { id: "para.numbers", label: "Numbering", icon: "ListOrdered", group: "Paragraph", run: () => chain().toggleOrderedList().run(), active: () => e().isActive("orderedList") },
  { id: "para.indent", label: "Increase indent", icon: "IndentIncrease", group: "Paragraph", run: () => indent(1) },
  { id: "para.outdent", label: "Decrease indent", icon: "IndentDecrease", group: "Paragraph", run: () => indent(-1) },
  { id: "para.left", label: "Align left", icon: "AlignLeft", group: "Paragraph", shortcut: "Ctrl+L", run: () => align("left"), active: () => aligned("left") },
  { id: "para.center", label: "Centre", icon: "AlignCenter", group: "Paragraph", shortcut: "Ctrl+E", run: () => align("center"), active: () => aligned("center") },
  { id: "para.right", label: "Align right", icon: "AlignRight", group: "Paragraph", shortcut: "Ctrl+R", run: () => align("right"), active: () => aligned("right") },
  { id: "para.justify", label: "Justify", icon: "AlignJustify", group: "Paragraph", shortcut: "Ctrl+J", run: () => align("justify"), active: () => aligned("justify") },
  { id: "para.marks", label: "Show/hide ¶", icon: "Pilcrow", group: "Paragraph", run: () => { S.showFormatting = !S.showFormatting; document.body.classList.toggle("show-marks", S.showFormatting); S.refresh(); }, active: () => S.showFormatting },
  { id: "para.spacing.1", label: "Line spacing 1.0", group: "Paragraph", run: () => lineSpacing("1"), hidden: true },
  { id: "para.spacing.115", label: "Line spacing 1.15", group: "Paragraph", run: () => lineSpacing("1.15"), hidden: true },
  { id: "para.spacing.15", label: "Line spacing 1.5", group: "Paragraph", run: () => lineSpacing("1.5"), hidden: true },
  { id: "para.spacing.2", label: "Line spacing 2.0", group: "Paragraph", run: () => lineSpacing("2"), hidden: true },
  { id: "para.dialog", label: "Paragraph settings…", icon: "Pilcrow", group: "Paragraph", run: () => dlg.showParagraph() },
  { id: "para.breakBefore", label: "Start on a new page", icon: "SeparatorHorizontal", group: "Paragraph", run: () => chain().setParagraphFormat({ pageBreakBefore: !e().getAttributes(e().isActive("heading") ? "heading" : "paragraph").pageBreakBefore }).run(), active: () => !!e().getAttributes(e().isActive("heading") ? "heading" : "paragraph").pageBreakBefore },
  { id: "para.quote", label: "Quote", icon: "Quote", group: "Styles", run: () => chain().toggleBlockquote().run(), active: () => e().isActive("blockquote") },

  // Styles
  { id: "style.normal", label: "Normal", group: "Styles", shortcut: "Ctrl+Shift+N", run: () => namedStyle(null), active: () => e().isActive("paragraph") && !e().isActive("blockquote") && !e().getAttributes("paragraph").styleName },
  { id: "style.title", label: "Title", group: "Styles", run: () => namedStyle("title"), active: () => e().isActive("paragraph", { styleName: "title" }) },
  { id: "style.subtitle", label: "Subtitle", group: "Styles", run: () => namedStyle("subtitle"), active: () => e().isActive("paragraph", { styleName: "subtitle" }) },
  ...[1, 2, 3, 4].map((l) => ({
    id: `style.h${l}`, label: `Heading ${l}`, group: "Styles", shortcut: l <= 3 ? `Ctrl+Alt+${l}` : undefined,
    run: () => chain().toggleHeading({ level: l as 1 | 2 | 3 | 4 }).run(), active: () => e().isActive("heading", { level: l }),
  })),
  { id: "style.code", label: "Code block", icon: "SquareCode", group: "Styles", run: () => chain().toggleCodeBlock().run(), active: () => e().isActive("codeBlock") },
  { id: "style.theme", label: "Document style (fonts & colours)…", icon: "Palette", group: "Design", run: (a) => dlg.showThemes(a) },

  // Insert
  { id: "ins.pageBreak", label: "Page break", icon: "SeparatorHorizontal", group: "Insert", shortcut: "Ctrl+Enter", run: () => chain().setPageBreak().run() },
  { id: "ins.table", label: "Table", icon: "Table", group: "Insert", run: (a) => (a ? dlg.insertTableMenu(a) : chain().insertTable({ rows: 3, cols: 3, withHeaderRow: true }).run()) },
  { id: "ins.image", label: "Pictures", icon: "Image", group: "Insert", run: insertImage },
  { id: "ins.link", label: "Link", icon: "Link", group: "Insert", shortcut: "Ctrl+K", run: insertLink, active: () => e().isActive("link") },
  { id: "ins.hr", label: "Horizontal line", icon: "Minus", group: "Insert", run: () => chain().setHorizontalRule().run() },
  { id: "ins.date", label: "Date & time", icon: "CalendarDays", group: "Insert", shortcut: "Alt+Shift+D", run: () => chain().insertContent(new Date().toLocaleDateString("en-GB", { day: "numeric", month: "long", year: "numeric" })).run() },
  { id: "ins.symbol", label: "Symbol", icon: "Omega", group: "Insert", run: (a) => (a ? dlg.symbolMenu(a) : undefined) },
  { id: "ins.headerFooter", label: "Header & footer…", icon: "PanelTop", group: "Insert", run: () => dlg.showHeaderFooter() },
  { id: "ins.pageNumbers", label: "Page numbers", icon: "Hash", group: "Insert", run: () => { S.doc.pageNumbers = !S.doc.pageNumbers; ops.markDirty(); toast(S.doc.pageNumbers ? "Page numbers on" : "Page numbers off"); }, active: () => S.doc.pageNumbers },
  { id: "ins.toc", label: "Table of contents", icon: "ListTree", group: "References", run: () => chain().insertTableOfContents(headingsWithPages()).run() },
  { id: "ins.tocUpdate", label: "Update table of contents", icon: "RefreshCw", group: "References", run: () => { if (!e().commands.refreshTableOfContents(headingsWithPages())) toast("There's no table of contents yet."); } },

  { id: "ins.footnote", label: "Insert footnote", icon: "Asterisk", group: "References", shortcut: "Ctrl+Alt+F", run: () => proof.newFootnote() },
  { id: "ins.footnoteEdit", label: "Edit footnote", icon: "PenLine", group: "References", run: (a) => proof.editFootnote(a) },
  { id: "ins.altText", label: "Alt text (describe picture)…", icon: "Captions", group: "Insert", run: () => proof.editAltText(), enabled: objectActive },
  { id: "ins.shapes", label: "Shapes", icon: "Shapes", group: "Insert", run: (a) => (a ? objects.shapesMenu(a) : objects.insertShape("rect")) },
  { id: "ins.chart", label: "Chart…", icon: "ChartColumn", group: "Insert", run: () => objects.chartDialog() },
  { id: "ins.equation", label: "Equation…", icon: "Sigma", group: "Insert", shortcut: "Alt+=", run: () => objects.equationDialog() },
  { id: "ins.editObject", label: "Edit chart, shape or equation…", icon: "PenLine", group: "Insert", run: () => { if (!objects.editObject()) toast("Click a chart, shape or equation first."); }, enabled: () => e().isActive("chart") || e().isActive("shape") || e().isActive("equation") },
  { id: "ins.wrapLeft", label: "Wrap text: picture on the left", icon: "PanelLeft", group: "Insert", run: () => chain().setObjectWrap("left").run(), enabled: objectActive },
  { id: "ins.wrapRight", label: "Wrap text: picture on the right", icon: "PanelRight", group: "Insert", run: () => chain().setObjectWrap("right").run(), enabled: objectActive },
  { id: "ins.wrapNone", label: "Wrap text: none", icon: "AlignJustify", group: "Insert", run: () => chain().setObjectWrap(null).run(), enabled: objectActive },

  // Table tools
  { id: "tbl.borders", label: "Table borders", icon: "Grid2x2", group: "Table", run: () => chain().updateAttributes("table", { borders: e().getAttributes("table").borders === false }).run(), active: () => e().isActive("table") && e().getAttributes("table").borders !== false, enabled: () => e().isActive("table") },
  { id: "tbl.rowAbove", label: "Insert row above", icon: "ArrowUpToLine", group: "Table", run: () => chain().addRowBefore().run(), enabled: () => e().can().addRowBefore() },
  { id: "tbl.rowBelow", label: "Insert row below", icon: "ArrowDownToLine", group: "Table", run: () => chain().addRowAfter().run(), enabled: () => e().can().addRowAfter() },
  { id: "tbl.colLeft", label: "Insert column left", icon: "ArrowLeftToLine", group: "Table", run: () => chain().addColumnBefore().run(), enabled: () => e().can().addColumnBefore() },
  { id: "tbl.colRight", label: "Insert column right", icon: "ArrowRightToLine", group: "Table", run: () => chain().addColumnAfter().run(), enabled: () => e().can().addColumnAfter() },
  { id: "tbl.delRow", label: "Delete row", icon: "Rows3", group: "Table", run: () => chain().deleteRow().run(), enabled: () => e().can().deleteRow() },
  { id: "tbl.delCol", label: "Delete column", icon: "Columns3", group: "Table", run: () => chain().deleteColumn().run(), enabled: () => e().can().deleteColumn() },
  { id: "tbl.merge", label: "Merge cells", icon: "TableCellsMerge", group: "Table", run: () => chain().mergeCells().run(), enabled: () => e().can().mergeCells() },
  { id: "tbl.split", label: "Split cell", icon: "TableCellsSplit", group: "Table", run: () => chain().splitCell().run(), enabled: () => e().can().splitCell() },
  { id: "tbl.header", label: "Header row", icon: "PanelTop", group: "Table", run: () => chain().toggleHeaderRow().run(), enabled: () => e().can().toggleHeaderRow() },
  { id: "tbl.delete", label: "Delete table", icon: "Trash2", group: "Table", run: () => chain().deleteTable().run(), enabled: () => e().can().deleteTable() },

  // Layout
  { id: "layout.setup", label: "Page setup…", icon: "Settings2", group: "Layout", run: () => dlg.showPageSetup() },
  { id: "layout.portrait", label: "Portrait", icon: "RectangleVertical", group: "Layout", run: () => dlg.setPage({ orientation: "portrait" }), active: () => S.doc.page.orientation === "portrait" },
  { id: "layout.landscape", label: "Landscape", icon: "RectangleHorizontal", group: "Layout", run: () => dlg.setPage({ orientation: "landscape" }), active: () => S.doc.page.orientation === "landscape" },
  ...([1, 2, 3] as const).map((n) => ({
    id: `layout.cols${n}`, label: `${["One", "Two", "Three"][n - 1]} column${n > 1 ? "s" : ""}`, icon: n === 1 ? "Square" : n === 2 ? "Columns2" : "Columns3", group: "Layout",
    run: () => { S.doc.columns = n; ops.markDirty(); }, active: () => S.doc.columns === n,
  })),
  ...dlg.MARGIN_PRESETS.map((p) => ({ id: `layout.margins.${p.name.toLowerCase()}`, label: `Margins: ${p.name}`, group: "Layout", run: () => dlg.setPage({ margins: p.mm }) })),
  ...(["A4", "Letter", "Legal", "A5"] as const).map((s) => ({ id: `layout.size.${s}`, label: `Paper size: ${s}`, group: "Layout", run: () => dlg.setPage({ size: s }), active: () => S.doc.page.size === s })),

  // Mailings
  { id: "mail.recipients", label: "Select recipients (CSV/Excel)…", icon: "Users", group: "Mailings", run: () => dlg.selectRecipients() },
  { id: "mail.field", label: "Insert merge field", icon: "Braces", group: "Mailings", run: (a) => (a ? dlg.insertMergeField(a) : undefined) },
  { id: "mail.preview", label: "Preview results", icon: "Eye", group: "Mailings", run: () => dlg.previewMerge(S.mergePreview >= 0 ? 0 : 1), active: () => S.mergePreview >= 0 },
  { id: "mail.next", label: "Next record", icon: "ChevronRight", group: "Mailings", run: () => dlg.previewMerge(1), hidden: true },
  { id: "mail.prev", label: "Previous record", icon: "ChevronLeft", group: "Mailings", run: () => dlg.previewMerge(-1), hidden: true },
  { id: "mail.finish", label: "Finish & merge to Word document", icon: "Merge", group: "Mailings", run: () => dlg.finishMerge("docx") },
  { id: "mail.template", label: "Start mail merge letter", icon: "Mail", group: "Mailings", run: () => import("./features/templates").then((m) => ops.newDocument(m.TEMPLATES.find((t) => t.id === "merge-letter"))) },

  // Review
  { id: "rev.grammar", label: "Editor: check writing", icon: "SpellCheck", group: "Review", shortcut: "F7", run: () => proof.openProofing() },
  { id: "ai.check", label: "AI: Check grammar & style", icon: "SpellCheck", group: "AI", run: () => ai.grammarCheck() },
  { id: "rev.thesaurus", label: "Thesaurus", icon: "BookA", group: "Review", shortcut: "Shift+F7", run: (a) => ai.thesaurus(a) },
  { id: "rev.wordCount", label: "Word count & readability", icon: "Gauge", group: "Review", run: () => dlg.showWordCount() },
  { id: "rev.comment", label: "New comment", icon: "MessageSquarePlus", group: "Review", shortcut: "Ctrl+Alt+M", run: () => panes.newComment() },
  { id: "rev.deleteComment", label: "Delete comment", icon: "MessageSquareX", group: "Review", run: () => panes.deleteCommentAtCursor() },
  { id: "rev.showComments", label: "Show comments", icon: "MessageSquare", group: "Review", run: () => panes.toggleCommentsPane(), active: () => document.body.classList.contains("show-comments") },
  { id: "rev.track", label: "Track changes", icon: "FileDiff", group: "Review", shortcut: "Ctrl+Shift+E", run: () => { e().commands.setTrackChanges(!trackOn()); toast(trackOn() ? "Track changes on" : "Track changes off"); }, active: trackOn },
  { id: "rev.accept", label: "Accept change", icon: "Check", group: "Review", run: () => { if (!e().commands.acceptChange()) toast("Put the cursor on a tracked change."); } },
  { id: "rev.reject", label: "Reject change", icon: "X", group: "Review", run: () => { if (!e().commands.rejectChange()) toast("Put the cursor on a tracked change."); } },
  { id: "rev.acceptAll", label: "Accept all changes", icon: "CheckCheck", group: "Review", run: () => e().commands.acceptAllChanges() },
  { id: "rev.rejectAll", label: "Reject all changes", icon: "XCircle", group: "Review", run: () => e().commands.rejectAllChanges() },
  { id: "rev.prev", label: "Previous change", icon: "ChevronLeft", group: "Review", run: () => gotoChange(-1) },
  { id: "rev.next", label: "Next change", icon: "ChevronRight", group: "Review", run: () => gotoChange(1) },

  // View
  { id: "view.zoomIn", label: "Zoom in", icon: "ZoomIn", group: "View", shortcut: "Ctrl+=", run: () => setZoom(S.zoom + 0.1) },
  { id: "view.zoomOut", label: "Zoom out", icon: "ZoomOut", group: "View", shortcut: "Ctrl+-", run: () => setZoom(S.zoom - 0.1) },
  { id: "view.zoom100", label: "100%", icon: "Search", group: "View", shortcut: "Ctrl+0", run: () => setZoom(1) },
  { id: "view.pageWidth", label: "Page width", icon: "MoveHorizontal", group: "View", run: () => {
    const canvas = document.getElementById("canvas")!;
    const page = document.getElementById("page")!;
    setZoom((canvas.clientWidth - 60) / page.offsetWidth);
  } },
  { id: "view.nav", label: "Navigation pane", icon: "ListTree", group: "View", run: () => panes.toggleNavPane(), active: () => document.body.classList.contains("show-nav") },
  { id: "view.focus", label: "Focus mode", icon: "Focus", group: "View", shortcut: "Ctrl+Shift+F", run: () => toggleFocus(), active: () => S.focusMode },
  { id: "view.dark", label: "Dark mode", icon: "Moon", group: "View", run: () => setDark(!S.settings.darkMode), active: () => S.settings.darkMode },
  { id: "view.fullscreen", label: "Full screen", icon: "Maximize", group: "View", shortcut: "F11", run: () => window.api.toggleFullscreen() },
  { id: "view.palette", label: "Command palette", icon: "Command", group: "View", shortcut: "Ctrl+Shift+P", run: () => import("./ui/palette").then((m) => m.openPalette()) },

  // AI
  { id: "ai.pane", label: "AI Assistant", icon: "Sparkles", group: "AI", shortcut: "Ctrl+Shift+A", run: () => ai.toggleAiPane(), active: () => document.body.classList.contains("show-ai") },
  ...ai.AI_ACTIONS.map((a) => ({ id: `ai.${a.id}`, label: `AI: ${a.label}`, icon: a.icon, group: "AI", run: () => ai.runAction(a.instruction, a.needsText) })),
  { id: "ai.draft", label: "AI: Draft from a prompt…", icon: "PenLine", group: "AI", run: async () => { const q = await prompt("Draft with AI", "What should I write?", "", "e.g. A thank-you letter to a client for their business this year"); if (q) ai.aiDraft(q); } },
  { id: "ai.settings", label: "AI settings…", icon: "Settings", group: "AI", run: () => dlg.showOptions("ai") },

  // Help
  { id: "help.shortcuts", label: "Keyboard shortcuts", icon: "Keyboard", group: "Help", run: () => dlg.showShortcuts() },
  { id: "help.updates", label: "Check for updates", icon: "RefreshCw", group: "Help", run: () => import("./features/updates").then((m) => m.checkForUpdatesNow()) },
  { id: "help.about", label: "About A.S.D Wordprocessing", icon: "Info", group: "Help", run: () => dlg.showAbout() },
];

export const COMMANDS = new Map(C.map((c) => [c.id, c]));

export function run(id: string, anchor?: HTMLElement) {
  const c = COMMANDS.get(id);
  if (!c) throw new Error(`Unknown command ${id}`);
  if (c.enabled && !c.enabled()) return;
  return c.run(anchor);
}

// ---------- keyboard shortcuts ----------

const KEYMAP: Record<string, string> = {
  "ctrl+n": "file.new", "ctrl+o": "file.open", "ctrl+s": "file.save", "f12": "file.saveAs", "ctrl+p": "file.print",
  "ctrl+f": "edit.find", "ctrl+h": "edit.replace", "ctrl+k": "ins.link", "ctrl+shift+v": "edit.pastePlain",
  "ctrl+l": "para.left", "ctrl+e": "para.center", "ctrl+r": "para.right", "ctrl+j": "para.justify",
  "ctrl+shift+>": "fmt.grow", "ctrl+shift+<": "fmt.shrink", "ctrl+]": "fmt.grow", "ctrl+[": "fmt.shrink",
  "ctrl+=": "fmt.sub", "ctrl+shift++": "fmt.sup",
  "ctrl+alt+1": "style.h1", "ctrl+alt+2": "style.h2", "ctrl+alt+3": "style.h3", "ctrl+shift+n": "style.normal",
  "ctrl+alt+m": "rev.comment", "ctrl+alt+f": "ins.footnote", "ctrl+shift+e": "rev.track", "f7": "rev.grammar", "shift+f7": "rev.thesaurus",
  "ctrl+shift+a": "ai.pane", "ctrl+shift+p": "view.palette", "ctrl+shift+f": "view.focus", "f11": "view.fullscreen",
  "ctrl+0": "view.zoom100", "ctrl+-": "view.zoomOut", "ctrl+shift+=": "view.zoomIn", "alt+shift+d": "ins.date",
  "ctrl+shift+c": "rev.wordCount",
};

export function handleShortcut(ev: KeyboardEvent): boolean {
  if (document.querySelector(".overlay")) return false;
  const k = ev.key.length === 1 ? ev.key.toLowerCase() : ev.key.toLowerCase();
  const combo = `${ev.ctrlKey || ev.metaKey ? "ctrl+" : ""}${ev.altKey ? "alt+" : ""}${ev.shiftKey ? "shift+" : ""}${k}`;
  // Ctrl+= is subscript in Word; Ctrl+Shift+= with "+" key.
  const id = KEYMAP[combo];
  if (!id) {
    if (combo === "escape" && S.focusMode) {
      toggleFocus(false);
      return true;
    }
    return false;
  }
  ev.preventDefault();
  run(id);
  return true;
}
