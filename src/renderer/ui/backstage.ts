// The File tab ("backstage") view: Home/New, Open, Save, Export, Print, History, Options.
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
        h("button", { class: "bs-tile", onclick: () => { closeBackstage(); run("file.open"); } }, icon("FolderOpen", 28), h("div", {}, h("strong", {}, "Browse"), h("div", { class: "muted small" }, "Word (.docx), web page, Markdown or text files"))),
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
          ["file.export.odt", "OpenDocument (.odt)", "For LibreOffice and other open-standard word processors.", "FileText"],
          ["file.export.rtf", "Rich Text Format (.rtf)", "Simple formatted text that almost any app can open.", "FileText"],
          ["file.export.html", "Web page (.html)", "For publishing online or emailing.", "Globe"],
          ["file.export.md", "Markdown (.md)", "Plain text with simple formatting marks.", "Hash"],
          ["file.export.txt", "Plain text (.txt)", "Text only, no formatting.", "Type"],
        ] as const).map(([cmd, title, desc, ico]) =>
          h("button", { class: "bs-tile", onclick: () => { closeBackstage(); run(cmd); } }, icon(ico, 28), h("div", {}, h("strong", {}, title), h("div", { class: "muted small" }, desc)))),
      );
      break;
    case "print":
      content.append(
        h("h1", {}, "Print"),
        h("div", { class: "print-summary" },
          h("p", {}, `${S.doc.page.size}, ${S.doc.page.orientation}, margins ${S.doc.page.margins.top}/${S.doc.page.margins.right}/${S.doc.page.margins.bottom}/${S.doc.page.margins.left} mm`),
          h("div", { class: "row gap" },
            h("button", { class: "btn primary big", onclick: () => { closeBackstage(); run("file.print"); } }, icon("Printer", 18), " Print"),
            h("button", { class: "btn big", onclick: () => { closeBackstage(); run("layout.setup"); } }, icon("Settings2", 18), " Page Setup"),
            h("button", { class: "btn big", onclick: () => { closeBackstage(); run("file.pdf"); } }, icon("FileDown", 18), " Save as PDF")),
          h("p", { class: "muted small" }, "Choose your printer, copies and page range in the next window. For page numbers on every page, switch on Insert ▸ Page Number, or print from the PDF.")),
      );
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
