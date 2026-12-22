// Renderer entry point: builds the window chrome, the editor and wires everything together.
import "@fontsource/stix-two-math/latin-400.css";
import "./styles.css";
import { S } from "./state";
import { createEditor } from "./editor";
import { defaultDocSettings, themeOf, themeCss, lineFactor, DEFAULT_SPACE_AFTER } from "./doc/model";
import { currentPage, layoutPages, syncContents } from "./layout";
import { h, icon } from "./ui/dom";
import { buildRibbon, updateRibbon, loadSystemFonts, selectTab } from "./ui/ribbon";
import { buildBackstage, openBackstage, closeBackstage } from "./ui/backstage";
import { COMMANDS, handleShortcut, run, setZoom } from "./commands";
import { buildAiPanel, updateProviderBadge } from "./panels/ai";
import { buildCommentsPane, buildNavPane, refreshComments, refreshNav } from "./panels/panes";
import { trackKey } from "./editor/extensions";
import { countWords } from "./features/text-tools";
import * as ops from "./docops";
import { editObjectAt } from "./panels/objects";
import logoMark from "./assets/logo-mark.png";
import { formatForName } from "../shared/formats";

const MM = 96 / 25.4;

async function boot() {
  S.settings = await window.api.getSettings();
  S.doc = defaultDocSettings(S.settings.defaultPage, S.settings.defaultTheme);
  S.doc.author = S.settings.authorName;

  const app = document.getElementById("app")!;
  const ribbon = h("div", { class: "ribbon", id: "ribbon" });

  // ----- title bar with quick access toolbar -----
  const qat = h("div", { class: "qat" },
    ...["file.save", "edit.undo", "edit.redo", "file.print"].map((id) => {
      const c = COMMANDS.get(id)!;
      return h("button", { class: "qat-btn", "data-cmd": id, title: `${c.label}${c.shortcut ? ` (${c.shortcut})` : ""}`, onclick: () => run(id) }, icon(c.icon!, 15));
    }));
  const titleText = h("div", { class: "title-text", id: "title-text" });
  const tellMe = h("button", { class: "tell-me", title: "Search for commands (Ctrl+Shift+P)", onclick: () => run("view.palette") }, icon("Search", 14), h("span", {}, "Search"), h("kbd", {}, "Ctrl+Shift+P"));
  const titlebar = h("header", { class: "titlebar" },
    h("img", { class: "logo", src: logoMark, alt: "", title: "A.S.D Wordprocessing" }),
    qat,
    titleText,
    tellMe,
    h("span", { class: "flex" }),
    h("button", { class: "title-btn", title: "Comments", onclick: () => run("rev.showComments") }, icon("MessageSquare", 15), h("span", {}, "Comments")),
    h("button", { class: "title-btn accent", title: "AI Assistant (Ctrl+Shift+A)", onclick: () => run("ai.pane") }, icon("Sparkles", 15), h("span", {}, "AI")),
    h("div", { class: "user-badge", id: "user-badge", title: "Options", onclick: () => run("file.options") }),
  );

  // ----- document canvas -----
  const editorHost = h("div", { class: "editor-host", id: "editor-host" });
  const pageLines = h("div", { class: "page-lines", id: "page-lines" });
  const page = h("div", { class: "page", id: "page" }, pageLines, editorHost);
  const canvas = h("div", { class: "canvas", id: "canvas" }, h("div", { class: "page-wrap", id: "page-wrap" }, page));
  canvas.addEventListener("mousedown", (e) => {
    // Clicking the grey area beside the page puts the cursor at the end, like Word.
    if (e.target === canvas || (e.target as HTMLElement).id === "page-wrap") {
      e.preventDefault();
      S.editor.commands.focus("end");
    }
  });
  canvas.addEventListener("dblclick", (e) => {
    const object = (e.target as HTMLElement).closest<HTMLElement>(".equation, [data-chart], [data-shape]");
    if (object) return editObjectAt(object);
    // The headers and footers sit behind the text layer, so look through it.
    if (document.elementsFromPoint(e.clientX, e.clientY).some((x) => x.classList.contains("hf-area"))) run("ins.headerFooter");
  });
  canvas.addEventListener("click", (e) => {
    const t = e.target as HTMLElement;
    const item = t.closest<HTMLElement>(".toc-item");
    if (item) gotoHeading(+item.dataset.tocI!);
    const note = t.closest<HTMLElement>(".footnote-row");
    if (note) run("ins.footnoteEdit", note);
    if (t.closest(".footnote-ref")) run("ins.footnoteEdit");
  });
  canvas.addEventListener("wheel", (e) => {
    if (e.ctrlKey) {
      e.preventDefault();
      setZoom(S.zoom + (e.deltaY < 0 ? 0.1 : -0.1));
    }
  }, { passive: false });

  // ----- status bar -----
  const zoomSlider = h("input", { type: "range", class: "zoom-slider", min: "25", max: "300", step: "5", value: "100", title: "Zoom" });
  zoomSlider.addEventListener("input", () => setZoom(+zoomSlider.value / 100));
  const status = h("footer", { class: "statusbar" },
    h("span", { class: "st-item", id: "st-pages", title: "Page" }),
    h("button", { class: "st-item st-btn", id: "st-words", title: "Word count", onclick: () => run("rev.wordCount") }),
    h("span", { class: "st-item", id: "st-lang", title: "Spelling language" }),
    h("button", { class: "st-item st-btn", id: "st-track", title: "Track changes (Ctrl+Shift+E)", onclick: () => run("rev.track") }),
    h("span", { class: "st-item muted", id: "autosave-state" }),
    h("span", { class: "flex" }),
    h("button", { class: "st-icon", title: "Focus mode (Ctrl+Shift+F)", onclick: () => run("view.focus") }, icon("Focus", 14)),
    h("button", { class: "st-icon", title: "Navigation pane", onclick: () => run("view.nav") }, icon("ListTree", 14)),
    h("button", { class: "st-icon", title: "Dark mode", onclick: () => run("view.dark") }, icon("Moon", 14)),
    h("button", { class: "st-icon", title: "Zoom out", onclick: () => run("view.zoomOut") }, icon("Minus", 14)),
    zoomSlider,
    h("button", { class: "st-icon", title: "Zoom in", onclick: () => run("view.zoomIn") }, icon("Plus", 14)),
    h("button", { class: "st-item st-btn zoom-pct", id: "st-zoom", title: "Zoom to 100%", onclick: () => run("view.zoom100") }),
  );

  const workspace = h("main", { class: "workspace" }, buildNavPane(), canvas, buildCommentsPane(), buildAiPanel());
  const focusExit = h("button", { class: "focus-exit", title: "Exit focus mode (Esc)", onclick: () => run("view.focus") }, icon("Minimize2", 16), " Exit focus");
  app.append(titlebar, ribbon, workspace, status, buildBackstage(), focusExit);

  // ----- editor -----
  S.editor = createEditor({
    element: editorHost,
    getAuthor: () => S.settings.authorName || "Author",
    onUpdate: () => {
      ops.markDirty(true);
      ops.scheduleBackgroundSaves();
      const as = document.getElementById("autosave-state");
      if (as) as.textContent = S.settings.autosave && S.file.path ? (S.file.lost?.length ? "AutoSave paused to protect the original" : "AutoSave on") : "";
      scheduleLayout();
      refreshComments();
      refreshNav();
    },
    onSelectionUpdate: () => scheduleRefresh(),
  });
  (window as unknown as { editor: unknown }).editor = S.editor; // handy for debugging and tests

  buildRibbon(ribbon, () => openBackstage());
  S.refresh = scheduleRefresh;

  // ----- events -----
  document.addEventListener("keydown", (e) => {
    if (document.body.classList.contains("show-backstage")) {
      if (e.key === "Escape") closeBackstage();
      return;
    }
    handleShortcut(e);
  }, true);
  window.addEventListener("resize", () => scheduleLayout());
  // Toolbar buttons must not steal focus (or the selection) from the document.
  document.addEventListener("mousedown", (e) => {
    const t = e.target as HTMLElement;
    if (t.closest(".ribbon button, .qat button, .statusbar button, .popup button") && !t.closest("input, select, textarea")) e.preventDefault();
  }, true);
  window.api.onMenu(async (cmd) => {
    if (cmd === "saveAndClose" && (await ops.saveDocument())) window.api.closeWindow();
  });
  window.api.onOpenPath((p) => ops.openDocument(p));

  // Drag and drop files onto the window to open them.
  document.addEventListener("dragover", (e) => e.preventDefault());
  document.addEventListener("drop", (e) => {
    const f = e.dataTransfer?.files?.[0];
    if (f && formatForName(f.name) && !(e.target as HTMLElement).closest(".ProseMirror")) {
      e.preventDefault();
      const path = window.api.pathForFile(f);
      if (path) ops.openDocument(path);
    }
  });

  ops.markDirty(false);
  refreshNow();
  loadSystemFonts();
  import("./features/updates").then((m) => m.initUpdates());
  updateProviderBadge();
  const splash = document.getElementById("splash");
  if (splash) {
    splash.classList.add("hide");
    setTimeout(() => splash.remove(), 700);
  }
  await ops.checkRecovery();
  if (!S.settings.authorName) setTimeout(() => import("./ui/dom").then((m) => m.toast("Tip: set your name in File ▸ Options so comments and changes show who made them.", 5000)), 1500);
  void selectTab;
}

// ---------- refresh & layout ----------

let refreshQueued = false;
function scheduleRefresh() {
  if (refreshQueued) return;
  refreshQueued = true;
  requestAnimationFrame(() => {
    refreshQueued = false;
    refreshNow();
  });
}

function refreshNow() {
  const d = S.doc;
  const theme = themeOf(d);
  document.body.classList.toggle("dark", S.settings.darkMode);
  document.getElementById("title-text")!.textContent = `${S.file.name}${S.dirty ? "" : " · Saved"}`;
  const initials = (S.settings.authorName || "?").split(/\s+/).map((p) => p[0]).join("").slice(0, 2).toUpperCase();
  document.getElementById("user-badge")!.textContent = initials;

  // Fonts and spacing
  const page = document.getElementById("page")!;
  const body = lineFactor(theme.bodyFont);
  page.style.setProperty("--body-font", `"${theme.bodyFont}", "Segoe UI", sans-serif`);
  page.style.setProperty("--heading-font", `"${theme.headingFont}", "Segoe UI", sans-serif`);
  page.style.setProperty("--body-size", `${theme.bodySize}pt`);
  page.style.setProperty("--hcolor", theme.headingColor);
  page.style.setProperty("--lf", String(body));
  page.style.setProperty("--lh", (theme.lineHeight * body).toFixed(3));
  page.style.setProperty("--after", `${theme.spaceAfter ?? DEFAULT_SPACE_AFTER}pt`);
  page.style.setProperty("--columns", String(d.columns));
  page.style.setProperty("--print-columns", d.columns > 1 ? String(d.columns) : "auto");
  let css = document.getElementById("theme-css");
  if (!css) document.head.append((css = h("style", { id: "theme-css" })));
  const rules = themeCss(theme, ".page .doc-content");
  if (css.textContent !== rules) css.textContent = rules;
  (document.getElementById("page-wrap") as HTMLElement).style.zoom = String(S.zoom);
  document.getElementById("ribbon")!.style.setProperty("--hcolor", theme.headingColor);

  // Status bar
  const track = trackKey.getState(S.editor.state)?.on ?? false;
  const sel = S.editor.state.selection;
  const words = countWords(S.editor.getText());
  const selWords = sel.empty ? 0 : countWords(S.editor.state.doc.textBetween(sel.from, sel.to, " ", " "));
  document.getElementById("st-words")!.textContent = selWords ? `${selWords} of ${words.toLocaleString("en-GB")} words` : `${words.toLocaleString("en-GB")} word${words === 1 ? "" : "s"}`;
  document.getElementById("st-lang")!.textContent = ({ "en-GB": "English (United Kingdom)", "en-US": "English (United States)" } as Record<string, string>)[S.settings.spellcheckLanguage] ?? S.settings.spellcheckLanguage;
  const st = document.getElementById("st-track")!;
  st.textContent = `Track Changes: ${track ? "On" : "Off"}`;
  st.classList.toggle("on", track);
  document.getElementById("st-zoom")!.textContent = `${Math.round(S.zoom * 100)}%`;
  (document.querySelector(".zoom-slider") as HTMLInputElement).value = String(Math.round(S.zoom * 100));
  document.body.classList.toggle("merge-preview", S.mergePreview >= 0);

  updateRibbon();
  scheduleLayout();
}

let layoutQueued = false;
let contentsTimer: number | undefined;
function scheduleLayout() {
  if (layoutQueued) return;
  layoutQueued = true;
  requestAnimationFrame(() => {
    layoutQueued = false;
    const total = layoutPages();
    const st = document.getElementById("st-pages")!;
    st.textContent = `Page ${currentPage()} of ${total}`;
    st.dataset.pages = String(total);
    // The contents table keeps itself up to date, a moment after the typing stops.
    clearTimeout(contentsTimer);
    contentsTimer = window.setTimeout(syncContents, 700);
  });
}

function gotoHeading(index: number) {
  let i = 0;
  let target = -1;
  S.editor.state.doc.descendants((n, pos) => {
    if (n.type.name === "heading" && n.textContent.trim() && i++ === index) target = pos;
  });
  if (target < 0) return;
  S.editor.chain().focus().setTextSelection(target + 1).run();
  (S.editor.view.nodeDOM(target) as HTMLElement | null)?.scrollIntoView({ block: "start", behavior: "smooth" });
}

boot().catch((err) => {
  document.body.innerHTML = `<pre style="padding:20px;color:#b00">Startup failed:\n${String(err?.stack ?? err)}</pre>`;
});
