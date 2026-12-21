// The File tab ("backstage") view: Home/New, Open, Save, Export, Print, History, Options.
import { OPEN_DESCRIPTION } from "../../shared/formats";
import { S } from "../state";
import { h, icon } from "./dom";
import { run } from "../commands";
import * as ops from "../docops";
import { templateGallery } from "../dialogs";
import logoMark from "../assets/logo-mark.png";

let root: HTMLElement;
let content: HTMLElement;
let current = "home";

export function buildBackstage(): HTMLElement {
  content = h("div", { class: "bs-content" });
  const nav = h("nav", { class: "bs-nav" },
    h("button", { class: "bs-back", title: "Back to document", onclick: () => closeBackstage() }, icon("ArrowLeft", 20)),
    h("div", { class: "bs-brand" }, h("img", { src: logoMark, alt: "" }), h("div", {}, h("div", { class: "bs-brand-1" }, "A.S.D"), h("div", { class: "bs-brand-2" }, "Wordprocessing"))),
    ...([
      ["home", "Home", "House"], ["new", "New", "FilePlus"], ["open", "Open", "FolderOpen"],
    ] as const).map(([id, label, ico]) => navBtn(id, label, ico)),
    h("div", { class: "bs-sep" }),
    h("button", { class: "bs-item", onclick: () => { closeBackstage(); run("file.save"); } }, icon("Save", 18), "Save"),
    h("button", { class: "bs-item", onclick: () => { closeBackstage(); run("file.saveAs"); } }, icon("Save", 18), "Save As"),
    navBtn("export", "Export", "FileOutput"),
    navBtn("print", "Print", "Printer"),
    navBtn("history", "Version History", "History"),
    h("span", { class: "flex" }),
    h("button", { class: "bs-item", onclick: () => { closeBackstage(); run("file.options"); } }, icon("Settings", 18), "Options"),
    h("button", { class: "bs-item", onclick: () => { closeBackstage(); run("help.about"); } }, icon("Info", 18), "About"),
  );
  root = h("div", { class: "backstage", id: "backstage" }, nav, content);
  root.addEventListener("keydown", (e) => {
    if (e.key === "Escape") closeBackstage();
  });
  return root;
}

function navBtn(id: string, label: string, ico: string) {
  return h("button", { class: "bs-item", "data-bs": id, onclick: () => show(id) }, icon(ico, 18), label);
}

export function openBackstage(section = "home") {
  document.body.classList.add("show-backstage");
  show(section);
  setTimeout(() => (root.querySelector(".bs-back") as HTMLElement)?.focus(), 0);
}

export function closeBackstage() {
  document.body.classList.remove("show-backstage");
  S.editor.commands.focus();
}

async function show(id: string) {
  current = id;
  root.querySelectorAll<HTMLElement>("[data-bs]").forEach((b) => b.classList.toggle("active", b.dataset.bs === id));
  content.innerHTML = "";
  const pick = (t: Parameters<typeof ops.newDocument>[0]) => { closeBackstage(); ops.newDocument(t); };
  switch (id) {
    case "home":
    case "new": {
      content.append(h("h1", {}, id === "home" ? greeting() : "New"), templateGallery(pick));
      if (id === "home") content.append(h("h2", {}, "Recent"), await recentList());
      break;
    }
    case "open":
      content.append(
        h("h1", {}, "Open"),
        h("button", { class: "bs-tile", onclick: () => { closeBackstage(); run("file.open"); } }, icon("FolderOpen", 28), h("div", {}, h("strong", {}, "Browse"), h("div", { class: "muted small" }, OPEN_DESCRIPTION))),
        h("h2", {}, "Recent"),
        await recentList(),
      );
      break;
    case "export":
      content.append(
        h("h1", {}, "Export"),
        ...([
          ["file.pdf", "PDF", "Fixed layout for sharing and printing. Page numbers included when switched on.", "FileDown"],
          ["file.export.docx", "Word document (.docx)", "Opens in Microsoft Word, keeping comments and tracked changes.", "FileText"],
          ["file.export.dotx", "Word template (.dotx)", "A starting point for new Word documents, like letterheads.", "FileText"],
          ["file.export.odt", "OpenDocument (.odt)", "For LibreOffice and other open-standard word processors.", "FileText"],
          ["file.export.rtf", "Rich Text Format (.rtf)", "Simple formatted text that almost any app can open.", "FileText"],
          ["file.export.html", "Web page (.html)", "For publishing online or emailing.", "Globe"],
          ["file.export.md", "Markdown (.md)", "Plain text with simple formatting marks.", "Hash"],
          ["file.export.txt", "Plain text (.txt)", "Text only, no formatting.", "Type"],
          ["file.export.epub", "E-book (.epub)", "For e-readers and book apps. Each Heading 1 starts a chapter.", "BookOpen"],
        ] as const).map(([cmd, title, desc, ico]) =>
          h("button", { class: "bs-tile", onclick: () => { closeBackstage(); run(cmd); } }, icon(ico, 28), h("div", {}, h("strong", {}, title), h("div", { class: "muted small" }, desc)))),
      );
      break;
    case "print":
      content.append(printView());
      break;
    case "history":
      closeBackstage();
      ops.showVersionHistory();
      break;
  }
  void current;
}

function greeting() {
  const hr = new Date().getHours();
  const name = S.settings.authorName ? `, ${S.settings.authorName.split(" ")[0]}` : "";
  return `${hr < 12 ? "Good morning" : hr < 18 ? "Good afternoon" : "Good evening"}${name}`;
}

async function recentList(): Promise<HTMLElement> {
  const recent = await window.api.getRecent();
  const list = h("div", { class: "recent-list" });
  if (!recent.length) list.append(h("p", { class: "muted" }, "Documents you open or save will appear here."));
  for (const p of recent) {
    const name = p.split(/[\\/]/).pop() ?? p;
    list.append(h("button", { class: "recent-item", onclick: () => { closeBackstage(); ops.openDocument(p); } },
      icon(/\.docx$/i.test(p) ? "FileText" : "File", 20), h("div", {}, h("div", {}, name), h("div", { class: "muted small" }, p))));
  }
  return list;
}

// ---------- Print (Word-style: settings on the left, live preview on the right) ----------

let lastPrinter = "";
let previewUrl = "";

function printView(): HTMLElement {
  const p = S.doc.page;
  const printer = h("select", { class: "input" }, h("option", { value: "" }, "Loading printers…")) as HTMLSelectElement;
  const copies = h("input", { class: "input", type: "number", min: "1", max: "99", value: "1", style: "width:70px" }) as HTMLInputElement;
  const pages = h("input", { class: "input", placeholder: "All pages (or e.g. 1-3, 5)" }) as HTMLInputElement;
  const preview = h("div", { class: "print-preview" }, h("div", { class: "muted" }, "Preparing preview…"));
  const doPrint = async (showDialog: boolean) => {
    lastPrinter = printer.value;
    closeBackstage();
    await ops.printDocument({ deviceName: printer.value || undefined, copies: +copies.value || 1, pages: pages.value, showDialog });
  };

  window.api.listPrinters().then((list) => {
    printer.innerHTML = "";
    if (!list.length) printer.append(h("option", { value: "" }, "Choose in the Windows print window"));
    const pick = lastPrinter || list.find((x) => x.isDefault)?.name || list[0]?.name || "";
    for (const x of list) printer.append(h("option", { value: x.name, selected: x.name === pick }, x.displayName + (x.isDefault ? " (default)" : "")));
  });

  // Render the preview after the backstage has painted.
  setTimeout(async () => {
    try {
      if (previewUrl) URL.revokeObjectURL(previewUrl);
      previewUrl = await ops.printPreviewUrl();
      preview.innerHTML = "";
      preview.append(h("embed", { src: `${previewUrl}#toolbar=0&navpanes=0&view=Fit`, type: "application/pdf", class: "print-embed" }));
    } catch {
      preview.innerHTML = "";
      preview.append(h("div", { class: "muted" }, "Preview isn't available, but you can still print."));
    }
  }, 50);

  return h("div", { class: "print-layout" },
    h("div", { class: "print-side" },
      h("h1", {}, "Print"),
      h("div", { class: "row gap", style: "align-items:flex-end" },
        h("button", { class: "print-big", onclick: () => doPrint(false) }, icon("Printer", 30), h("span", {}, "Print")),
        h("label", { class: "field" }, h("span", {}, "Copies"), copies)),
      h("label", { class: "field" }, h("span", {}, "Printer"), printer),
      h("label", { class: "field" }, h("span", {}, "Pages"), pages),
      h("div", { class: "print-setting" }, icon("File", 16), h("span", {}, `${p.size}, ${p.orientation === "landscape" ? "Landscape" : "Portrait"}`)),
      h("div", { class: "print-setting" }, icon("Columns2", 16), h("span", {}, `Margins ${p.margins.top} / ${p.margins.right} / ${p.margins.bottom} / ${p.margins.left} mm`)),
      h("div", { class: "print-actions" },
        h("button", { class: "btn", onclick: () => { closeBackstage(); run("layout.setup"); } }, icon("Settings2", 15), " Page Setup"),
        h("button", { class: "btn", onclick: () => doPrint(true) }, icon("SlidersHorizontal", 15), " Printer properties…"),
        h("button", { class: "btn", onclick: () => { closeBackstage(); ops.printViaPdf(); } }, icon("FileDown", 15), " Print from PDF viewer")),
      h("p", { class: "muted small" }, "Page numbers print on every page when Insert ▸ Page Number is on.")),
    preview);
}
