// Renderer entry point: builds the window chrome, the editor and wires everything together.
import "./styles.css";
import { S } from "./state";
import { createEditor } from "./editor";
import { defaultDocSettings, themeById, PAGE_SIZES_MM, fillTokens } from "./doc/model";
import { h, icon } from "./ui/dom";
import { buildRibbon, updateRibbon, loadSystemFonts, selectTab } from "./ui/ribbon";
import { buildBackstage, openBackstage, closeBackstage } from "./ui/backstage";
import { COMMANDS, handleShortcut, run, setZoom } from "./commands";
import { buildAiPanel, updateProviderBadge } from "./panels/ai";
import { buildCommentsPane, buildNavPane, refreshComments, refreshNav } from "./panels/panes";
import { trackKey } from "./editor/extensions";
import { countWords } from "./features/text-tools";
import * as ops from "./docops";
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
  const headerArea = h("div", { class: "hf-area header-area", id: "header-area", title: "Double-click to edit the header", ondblclick: () => run("ins.headerFooter") });
  const footerArea = h("div", { class: "hf-area footer-area", id: "footer-area", title: "Double-click to edit the footer", ondblclick: () => run("ins.headerFooter") });
  const editorHost = h("div", { class: "editor-host", id: "editor-host" });
  const pageLines = h("div", { class: "page-lines", id: "page-lines" });
  const page = h("div", { class: "page", id: "page" }, headerArea, pageLines, editorHost, footerArea);
  const canvas = h("div", { class: "canvas", id: "canvas" }, h("div", { class: "page-wrap", id: "page-wrap" }, page));
  canvas.addEventListener("mousedown", (e) => {
    // Clicking the grey area beside the page puts the cursor at the end, like Word.
    if (e.target === canvas || (e.target as HTMLElement).id === "page-wrap") {
      e.preventDefault();
      S.editor.commands.focus("end");
    }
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
      if (as) as.textContent = S.settings.autosave && S.file.path ? "AutoSave on" : "";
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
  const theme = themeById(d.theme);
  document.body.classList.toggle("dark", S.settings.darkMode);
  document.getElementById("title-text")!.textContent = `${S.file.name}${S.dirty ? "" : " · Saved"}`;
  const initials = (S.settings.authorName || "?").split(/\s+/).map((p) => p[0]).join("").slice(0, 2).toUpperCase();
  document.getElementById("user-badge")!.textContent = initials;

  // Page geometry
  const page = document.getElementById("page")!;
  const [wMm, hMm] = PAGE_SIZES_MM[d.page.size];
  const land = d.page.orientation === "landscape";
  const w = land ? hMm : wMm;
  const m = d.page.margins;
  page.style.width = `${w}mm`;
  page.style.padding = `${m.top}mm ${m.right}mm ${m.bottom}mm ${m.left}mm`;
  page.style.setProperty("--body-font", `"${theme.bodyFont}", "Segoe UI", sans-serif`);
  page.style.setProperty("--heading-font", `"${theme.headingFont}", "Segoe UI", sans-serif`);
  page.style.setProperty("--body-size", `${theme.bodySize}pt`);
  page.style.setProperty("--hcolor", theme.headingColor);
  page.style.setProperty("--lh", String(theme.lineHeight));
  page.style.setProperty("--columns", String(d.columns));
  (document.getElementById("page-wrap") as HTMLElement).style.zoom = String(S.zoom);
  document.getElementById("ribbon")!.style.setProperty("--hcolor", theme.headingColor);

  const header = document.getElementById("header-area")!;
  const footer = document.getElementById("footer-area")!;
  header.style.height = `${m.top}mm`;
  footer.style.height = `${m.bottom}mm`;
  header.textContent = fillTokens(d.header, 1, "#");
  const footText = d.footer || (d.pageNumbers ? "Page {PAGE} of {PAGES}" : "");
  footer.textContent = fillTokens(footText, "#", "#");
  header.classList.toggle("empty", !d.header);
  footer.classList.toggle("empty", !footText);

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
  void hMm;
}

let layoutQueued = false;
function scheduleLayout() {
  if (layoutQueued) return;
  layoutQueued = true;
  requestAnimationFrame(() => {
    layoutQueued = false;
    layoutPages();
  });
}

/** Approximate pagination: page breaks push content to the next page, and page boundaries are marked. */
function layoutPages() {
  const d = S.doc;
  const [wMm, hMm] = PAGE_SIZES_MM[d.page.size];
  const pageHmm = d.page.orientation === "landscape" ? wMm : hMm;
  const contentH = (pageHmm - d.page.margins.top - d.page.margins.bottom) * MM;
  const host = document.querySelector<HTMLElement>("#editor-host .ProseMirror");
  if (!host || contentH <= 50) return;

  const breaks = host.querySelectorAll<HTMLElement>(".page-break");
  breaks.forEach((b) => (b.style.height = ""));
  breaks.forEach((b) => {
    const top = b.offsetTop;
    const next = (Math.floor(top / contentH) + 1) * contentH;
    b.style.height = `${Math.max(20, next - top)}px`;
  });

  const total = Math.max(1, Math.ceil((host.scrollHeight - 2) / contentH));
  host.style.minHeight = `${total * contentH}px`;

  const lines = document.getElementById("page-lines")!;
  lines.innerHTML = "";
  const top = d.page.margins.top * MM;
  for (let i = 1; i < total; i++) {
    lines.append(h("div", { class: "page-line", style: `top:${top + i * contentH}px` }, h("span", {}, `Page ${i + 1}`)));
  }

  // Caret page
  let current = 1;
  try {
    const caret = S.editor.view.coordsAtPos(S.editor.state.selection.head);
    const hostTop = host.getBoundingClientRect().top;
    current = Math.min(total, Math.floor(((caret.top - hostTop) / S.zoom) / contentH) + 1);
  } catch {
    /* view not ready */
  }
  const st = document.getElementById("st-pages")!;
  st.textContent = `Page ${Math.max(1, current)} of ${total}`;
  st.dataset.pages = String(total);
  const footer = document.getElementById("footer-area")!;
  if (!footer.classList.contains("empty")) footer.textContent = fillTokens(d.footer || "Page {PAGE} of {PAGES}", total, total);
  const header = document.getElementById("header-area")!;
  if (!header.classList.contains("empty")) header.textContent = fillTokens(d.header, 1, total);
}

boot().catch((err) => {
  document.body.innerHTML = `<pre style="padding:20px;color:#b00">Startup failed:\n${String(err?.stack ?? err)}</pre>`;
});
