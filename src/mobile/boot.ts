// Runs before the editor starts in the Android app: installs the phone version of
// window.api and adapts the Windows layout for a touch screen.
import "./mobile.css";
import { androidApi, scheduleUpdateCheck, shareDocument, watchIncomingFiles } from "./api";
import { installNativeFetch } from "./native-fetch";
import { Native } from "./native";

installNativeFetch();
window.api = androidApi;
document.body.classList.add("mobile", "mobile-view");

const VIEW_KEY = "asd.mobileView";
if (localStorage.getItem(VIEW_KEY) === "print") document.body.classList.remove("mobile-view");

// Wait for the editor's window to be built, then add the phone touches.
const ready = new Promise<void>((resolve) => {
  const check = () => (document.getElementById("st-zoom") && !document.getElementById("splash") ? resolve() : setTimeout(check, 100));
  check();
});

ready.then(async () => {
  const [{ h, icon, toast, popupMenu }, ops, { S }, commands, ai, panes, backstage, ribbon] = await Promise.all([
    import("../renderer/ui/dom"),
    import("../renderer/docops"),
    import("../renderer/state"),
    import("../renderer/commands"),
    import("../renderer/panels/ai"),
    import("../renderer/panels/panes"),
    import("../renderer/ui/backstage"),
    import("../renderer/ui/ribbon"),
  ]);

  // ----- Share button in the title bar -----
  const share = async () => {
    try {
      const format = S.file.format === "odt" || S.file.format === "rtf" ? S.file.format : "docx";
      const { data, encoding } = await ops.serialise(format);
      await shareDocument(S.file.name, format, data, encoding);
    } catch (err) {
      toast(`Couldn't share: ${err instanceof Error ? err.message : String(err)}`, 4000);
    }
  };
  const aiBtn = document.querySelector(".titlebar .title-btn.accent");
  aiBtn?.before(h("button", { class: "title-btn", title: "Share", onclick: share }, icon("Share2", 18)));

  // ----- Mobile view (text fits the screen) or Print Layout (the real page) -----
  const viewBtn = h("button", { class: "st-item st-btn", id: "st-view" });
  const setView = (mobile: boolean) => {
    document.body.classList.toggle("mobile-view", mobile);
    localStorage.setItem(VIEW_KEY, mobile ? "mobile" : "print");
    viewBtn.textContent = mobile ? "Mobile view" : "Print Layout";
    if (mobile) commands.setZoom(1);
    else requestAnimationFrame(() => commands.run("view.pageWidth"));
  };
  viewBtn.addEventListener("click", () => setView(!document.body.classList.contains("mobile-view")));
  document.getElementById("st-words")?.after(viewBtn);
  setView(document.body.classList.contains("mobile-view"));
  addEventListener("orientationchange", () => {
    if (!document.body.classList.contains("mobile-view")) setTimeout(() => commands.run("view.pageWidth"), 300);
  });

  // Pinch to zoom the page in Print Layout.
  let pinch: { dist: number; zoom: number } | null = null;
  const canvas = document.getElementById("canvas")!;
  const dist = (t: TouchList) => Math.hypot(t[0].clientX - t[1].clientX, t[0].clientY - t[1].clientY);
  canvas.addEventListener("touchstart", (e) => {
    if (e.touches.length === 2 && !document.body.classList.contains("mobile-view")) pinch = { dist: dist(e.touches), zoom: S.zoom };
  }, { passive: true });
  canvas.addEventListener("touchmove", (e) => {
    if (pinch && e.touches.length === 2) {
      e.preventDefault();
      commands.setZoom(pinch.zoom * (dist(e.touches) / pinch.dist));
    }
  }, { passive: false });
  canvas.addEventListener("touchend", () => (pinch = null));

  // ----- Ribbon as a bottom sheet, with a quick formatting bar above the keyboard -----
  const body = document.body.classList;
  const ribbonEl = document.getElementById("ribbon")!;
  const sheetTitle = h("div", { class: "rb-sheet-title" });
  const setTitle = () => {
    const active = ribbonEl.querySelector<HTMLElement>(".rb-tab.active");
    sheetTitle.textContent = active?.textContent ?? "";
  };
  const openSheet = (tab?: string) => {
    if (tab) ribbon.selectTab(tab);
    setTitle();
    body.add("sheet-open");
  };
  const closeSheet = () => body.remove("sheet-open");
  ribbonEl.prepend(h("div", { class: "rb-sheet-head" },
    h("span", { class: "rb-sheet-grip" }),
    sheetTitle,
    h("button", { class: "icon-btn", title: "Close", onclick: closeSheet }, icon("X", 18))));
  const scrim = h("div", { class: "sheet-scrim", onclick: closeSheet });
  document.getElementById("app")!.append(scrim);
  ribbonEl.addEventListener("click", (e) => {
    const t = e.target as HTMLElement;
    if (t.closest(".rb-tab")) {
      if (t.closest(".file-tab")) closeSheet();
      else setTitle();
      return;
    }
    // One-off commands close the sheet; formatting toggles and drop-downs keep it open.
    const btn = t.closest<HTMLElement>("button");
    if (!btn || btn.closest(".rb-sheet-head")) return;
    if (btn.matches(".rb-tiny, .rb-arrow, .combo-arrow, .rb-drop, .rb-drop-tiny, .style-tile, .theme-mini") || btn.closest(".rb-split")) return;
    setTimeout(closeSheet, 120);
  });

  const qb = (id: string) => {
    const c = commands.COMMANDS.get(id)!;
    return h("button", { class: "qb-btn", "data-cmd": id, title: c.label, "aria-label": c.label, onclick: () => commands.run(id) }, icon(c.icon ?? "Square", 21));
  };
  const highlight = h("button", { class: "qb-btn", title: "Highlight", "aria-label": "Highlight", onclick: () => {
    const ch = S.editor.chain().focus();
    (S.editor.isActive("highlight") ? ch.unsetHighlight() : ch.setHighlight({ color: "#ffff00" })).run();
  } }, icon("Highlighter", 21), h("span", { class: "qb-swatch" }));
  const ALIGN = [["para.left", "AlignLeft"], ["para.center", "AlignCenter"], ["para.right", "AlignRight"], ["para.justify", "AlignJustify"]] as const;
  const alignIcon = h("span", {}, icon("AlignLeft", 21));
  const align: HTMLButtonElement = h("button", { class: "qb-btn", title: "Alignment", "aria-label": "Alignment", onclick: () =>
    popupMenu(align, ALIGN.map(([id, ico]) => ({ label: commands.COMMANDS.get(id)!.label, icon: ico, checked: !!commands.COMMANDS.get(id)!.active?.(), run: () => commands.run(id) }))) }, alignIcon);
  const quickbar = h("div", { class: "quickbar", id: "quickbar" },
    qb("fmt.bold"), qb("fmt.italic"), qb("fmt.underline"), highlight,
    h("span", { class: "qb-sep" }),
    qb("para.bullets"), qb("para.numbers"), align,
    h("button", { class: "qb-btn qb-more", title: "All tools", onclick: () => (body.contains("sheet-open") ? closeSheet() : openSheet()) }, icon("LayoutGrid", 18), "Tools"));
  // Keep the keyboard and the selection when the bar is tapped.
  quickbar.addEventListener("mousedown", (e) => e.preventDefault());
  document.querySelector(".statusbar")!.before(quickbar);
  const refreshQuickbar = () => {
    highlight.classList.toggle("active", S.editor.isActive("highlight"));
    const a = ALIGN.find(([id]) => commands.COMMANDS.get(id)!.active?.())?.[1] ?? "AlignLeft";
    if (alignIcon.dataset.icon !== a) {
      alignIcon.dataset.icon = a;
      alignIcon.replaceChildren(icon(a, 21));
    }
  };
  S.editor.on("selectionUpdate", refreshQuickbar);
  S.editor.on("transaction", refreshQuickbar);
  S.refresh();

  // ----- Keyboard: the status bar steps aside while typing -----
  const vv = window.visualViewport;
  let fullHeight = window.innerHeight;
  const onResize = () => {
    const hgt = vv?.height ?? window.innerHeight;
    if (hgt > fullHeight) fullHeight = hgt;
    document.body.classList.toggle("kb-open", fullHeight - hgt > 150);
  };
  vv?.addEventListener("resize", onResize);
  addEventListener("orientationchange", () => setTimeout(() => {
    fullHeight = vv?.height ?? window.innerHeight;
    onResize();
  }, 400));

  // ----- Back button closes whatever is open, then leaves the app -----
  await Native.addListener("backButton", () => {
    const b = document.body.classList;
    const popup = document.querySelector(".popup, .combo-list");
    const overlay = document.querySelector(".overlay");
    if (popup) popup.remove();
    else if (overlay) document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
    else if (b.contains("sheet-open")) b.remove("sheet-open");
    else if (b.contains("show-backstage")) backstage.closeBackstage();
    else if (b.contains("show-ai")) ai.toggleAiPane(false);
    else if (b.contains("show-comments")) panes.toggleCommentsPane(false);
    else if (b.contains("show-nav")) panes.toggleNavPane(false);
    else if (S.focusMode) commands.toggleFocus(false);
    else void Native.minimize();
  });

  // ----- Save the recovery copy when the app goes to the background -----
  document.addEventListener("visibilitychange", () => {
    if (document.visibilityState === "hidden" && S.dirty) void window.api.writeRecovery(ops.snapshot());
  });

  await watchIncomingFiles();
  scheduleUpdateCheck();
});
