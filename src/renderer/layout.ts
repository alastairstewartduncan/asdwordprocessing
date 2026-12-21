// Page layout on screen: the sheets of paper, their headers and footers, and page numbers.
//
// The browser breaks the text into pages itself: the editor is a set of columns one page
// high that wrap downwards (CSS column-wrap), with a gap for the margins and the space
// between sheets. Printing uses the browser's own page breaking, which follows the same
// rules, so pages come out as shown.
import { S } from "./state";
import { fillTokens, hfLayout, hfPictures, PAGE_SIZES_MM, type TocItem } from "./doc/model";
import { h } from "./ui/dom";

const MM = 96 / 25.4;
/** The grey space between two sheets. */
const SHEET_GAP = 24;

const canPage = typeof CSS !== "undefined" && CSS.supports("column-wrap", "wrap") && CSS.supports("column-height", "100px");

interface Geometry {
  sheetH: number;
  contentH: number;
  /** Distance from the top of one page's text to the next. */
  step: number;
}

function geometry(): Geometry {
  const p = S.doc.page;
  const [w, hgt] = PAGE_SIZES_MM[p.size];
  const sheetH = (p.orientation === "landscape" ? w : hgt) * MM;
  const contentH = Math.max(60, sheetH - (p.margins.top + p.margins.bottom) * MM);
  return { sheetH, contentH, step: canPage ? sheetH + SHEET_GAP : contentH };
}

const host = () => document.querySelector<HTMLElement>("#editor-host .ProseMirror");
const reflowing = () => document.body.classList.contains("mobile-view");

let drawn = "";

/** Lays the pages out and returns how many there are. */
export function layoutPages(): number {
  const el = host();
  const page = document.getElementById("page")!;
  if (!el) return 1;
  const d = S.doc;
  const p = d.page;
  const g = geometry();
  const [w, hgt] = PAGE_SIZES_MM[p.size];
  const m = p.margins;
  page.style.width = `${p.orientation === "landscape" ? hgt : w}mm`;
  page.style.padding = `${m.top}mm ${m.right}mm ${m.bottom}mm ${m.left}mm`;
  page.style.setProperty("--col-h", `${g.contentH}px`);
  page.style.setProperty("--row-gap", `${g.step - g.contentH}px`);
  page.classList.toggle("paged", canPage);
  page.classList.toggle("continuous", !canPage);

  let total: number;
  if (canPage) {
    el.style.minHeight = `${g.contentH}px`;
    total = Math.max(1, Math.round((el.offsetHeight + g.step - g.contentH) / g.step));
  } else {
    // Older Android web views: one long sheet with the page boundaries marked.
    const breaks = el.querySelectorAll<HTMLElement>(".page-break");
    breaks.forEach((b) => (b.style.height = ""));
    breaks.forEach((b) => {
      const next = (Math.floor(b.offsetTop / g.contentH) + 1) * g.contentH;
      b.style.height = `${Math.max(20, next - b.offsetTop)}px`;
    });
    total = Math.max(1, Math.ceil((el.scrollHeight - 2) / g.contentH));
    el.style.minHeight = `${total * g.contentH}px`;
  }

  // Redraw the sheets only when something about them changed.
  const key = JSON.stringify([total, p, canPage, d.header, d.footer, d.pageNumbers, d.differentFirst, d.firstHeader, d.firstFooter, d.headerAlign, d.footerAlign, hfPictures(d).map((x) => [x.src.length, x.src.slice(-40), x.width, x.height, x.align]), !!d.firstHeaderPicture, !!d.footerPicture]);
  if (key !== drawn) {
    drawn = key;
    const box = document.getElementById("page-lines")!;
    box.replaceChildren();
    const flex = { left: "flex-start", center: "center", right: "flex-end" };
    const area = (kind: "header" | "footer", n: number, height: number) => {
      const l = hfLayout(d, kind, n === 1);
      const x = l.picture;
      return h("div", { class: `hf-area ${kind}-area${l.text || x ? "" : " empty"}`, title: `Double-click to edit the ${kind}`, style: `height:${height}mm;padding:0 ${m.right}mm 0 ${m.left}mm;justify-content:${flex[l.align]}${l.textTop !== undefined ? `;align-items:flex-start;padding-top:${l.textTop}mm` : ""}` },
        x ? h("img", { src: x.src, alt: "", style: `position:absolute;top:${x.top}mm;width:${x.width}mm;height:${x.height}mm;${x.align === "left" ? `left:${m.left}mm` : x.align === "right" ? `right:${m.right}mm` : "left:50%;transform:translateX(-50%)"}` }) : null,
        fillTokens(l.text, canPage || kind === "header" ? n : total, total));
    };
    for (let i = 0; i < (canPage ? total : 1); i++) {
      const n = i + 1;
      box.append(h("div", { class: "sheet", style: `top:${i * g.step}px;height:${g.sheetH}px` },
        area("header", n, m.top),
        area("footer", n, m.bottom)));
    }
    if (!canPage) for (let i = 1; i < total; i++) box.append(h("div", { class: "page-line", style: `top:${m.top * MM + i * g.contentH}px` }, h("span", {}, `Page ${i + 1}`)));
  }
  return total;
}

const pageAt = (clientY: number) => {
  const el = host()!;
  return Math.max(1, Math.floor((clientY - el.getBoundingClientRect().top + 1) / S.zoom / geometry().step) + 1);
};

/** The page the cursor is on. */
export function currentPage(): number {
  try {
    return pageAt(S.editor.view.coordsAtPos(S.editor.state.selection.head).top);
  } catch {
    return 1; // the view isn't ready
  }
}

/** Headings with the page each one is on, for the table of contents. */
export function headingsWithPages(): TocItem[] {
  const out: TocItem[] = [];
  S.editor.state.doc.descendants((n, pos) => {
    if (n.type.name !== "heading") return;
    const text = n.textBetween(0, n.content.size, " ").trim();
    if (!text) return;
    const dom = S.editor.view.nodeDOM(pos) as HTMLElement | null;
    out.push({ level: n.attrs.level, text, ...(dom && !reflowing() ? { page: pageAt(dom.getBoundingClientRect().top) } : {}) });
  });
  return out;
}

/** Brings any table of contents up to date without adding an undo step or marking the document as changed. */
export function syncContents() {
  const ed = S.editor;
  const { tr } = ed.state;
  const same = (a: TocItem[], b: TocItem[]) => a.length === b.length && a.every((x, i) => x.text === b[i].text && x.level === b[i].level && (b[i].page === undefined || x.page === b[i].page));
  let items: TocItem[] | null = null;
  ed.state.doc.descendants((n, pos) => {
    if (n.type.name !== "tableOfContents") return;
    items ??= headingsWithPages();
    if (!same(n.attrs.items ?? [], items)) tr.setNodeMarkup(pos, undefined, { ...n.attrs, items });
  });
  if (tr.docChanged) ed.view.dispatch(tr.setMeta("addToHistory", false).setMeta("preventUpdate", true).setMeta("tc-skip", true));
}
