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
  const [{ h, icon, toast }, ops, { S }, commands, ai, panes, backstage] = await Promise.all([
    import("../renderer/ui/dom"),
    import("../renderer/docops"),
    import("../renderer/state"),
    import("../renderer/commands"),
    import("../renderer/panels/ai"),
    import("../renderer/panels/panes"),
    import("../renderer/ui/backstage"),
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

  // ----- Keyboard: hide the ribbon's buttons while typing, tap a tab to bring them back -----
  const vv = window.visualViewport;
  let fullHeight = window.innerHeight;
  const onResize = () => {
    const hgt = vv?.height ?? window.innerHeight;
    if (hgt > fullHeight) fullHeight = hgt;
    const kb = fullHeight - hgt > 150;
    document.body.classList.toggle("kb-open", kb);
    if (!kb) document.body.classList.remove("kb-ribbon");
  };
  vv?.addEventListener("resize", onResize);
  addEventListener("orientationchange", () => setTimeout(() => {
    fullHeight = vv?.height ?? window.innerHeight;
    onResize();
  }, 400));
  document.querySelector(".rb-tabs")?.addEventListener("click", (e) => {
    if (document.body.classList.contains("kb-open") && (e.target as HTMLElement).closest(".rb-tab:not(.file-tab)")) {
      document.body.classList.add("kb-ribbon");
    }
  });

  // ----- Back button closes whatever is open, then leaves the app -----
  await Native.addListener("backButton", () => {
    const b = document.body.classList;
    const popup = document.querySelector(".popup, .combo-list");
    const overlay = document.querySelector(".overlay");
    if (popup) popup.remove();
    else if (overlay) document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
    else if (b.contains("show-backstage")) backstage.closeBackstage();
    else if (b.contains("show-ai")) ai.toggleAiPane(false);
    else if (b.contains("show-comments")) panes.toggleCommentsPane(false);
    else if (b.contains("show-nav")) panes.toggleNavPane(false);
    else if (b.contains("kb-ribbon")) b.remove("kb-ribbon");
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
