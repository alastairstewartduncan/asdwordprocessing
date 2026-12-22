// The Editor check (F7): instant, offline findings, with the AI check one click away.
import { S } from "../state";
import { checkAccessibility, checkWriting, type DocShape, type Finding } from "../features/proofing";
import { h, icon, openDialog, toast } from "../ui/dom";
import { grammarCheck } from "./ai";

interface Block {
  pos: number;
  text: string;
}

/** Each paragraph's text, one character per document position, so findings map straight back. */
function textBlocks(): Block[] {
  const out: Block[] = [];
  S.editor.state.doc.descendants((n, pos) => {
    if (!n.isTextblock) return true;
    if (n.type.name === "codeBlock") return false;
    let text = "";
    n.forEach((c) => {
      const gone = c.marks.some((m) => m.type.name === "deletion");
      text += c.isText && !gone ? c.text : "\ufffc".repeat(c.nodeSize);
    });
    out.push({ pos: pos + 1, text });
    return false;
  });
  return out;
}

function shape(): DocShape {
  const d: DocShape = { headings: [], imagesWithoutAlt: 0, tablesWithoutHeader: 0, vagueLinks: [] };
  S.editor.state.doc.descendants((n) => {
    if (n.type.name === "heading" && n.textContent.trim()) d.headings.push({ level: n.attrs.level, text: n.textContent });
    if (n.type.name === "image" && !String(n.attrs.alt ?? "").trim()) d.imagesWithoutAlt++;
    if (n.type.name === "table" && n.attrs.borders !== false && n.childCount > 1 && n.firstChild?.firstChild?.type.name !== "tableHeader") d.tablesWithoutHeader++;
    if (n.isText && n.marks.some((m) => m.type.name === "link") && /^(click here|here|this link|link|read more|more)$/i.test(n.text!.trim())) d.vagueLinks.push(n.text!.trim());
  });
  return d;
}

export function openProofing() {
  const list = h("div", { class: "grammar-list" });
  const draw = () => {
    const blocks = textBlocks();
    const found = checkWriting(blocks.map((b) => b.text), { uk: S.settings.spellcheckLanguage === "en-GB" });
    const access = checkAccessibility(shape());
    list.replaceChildren();
    const range = (f: Finding) => ({ from: blocks[f.block].pos + f.from, to: blocks[f.block].pos + f.to });
    const fixable = found.filter((f) => f.fix !== undefined);
    const apply = (fs: Finding[]) => {
      // Last first, so earlier positions stay right.
      const c = S.editor.chain();
      for (const f of [...fs].reverse()) c.insertContentAt(range(f), { type: "text", text: f.fix!, marks: marksAt(range(f).from) }, { updateSelection: false });
      c.run();
      draw();
    };
    list.append(h("div", { class: "row gap" },
      h("p", { class: "muted flex" }, found.length ? `${found.length} suggestion${found.length > 1 ? "s" : ""}, checked on this device.` : "No writing issues found on this device."),
      fixable.length > 1 ? h("button", { class: "btn", onclick: () => apply(withoutOverlaps(fixable)) }, `Fix all ${fixable.length}`) : null));
    for (const f of found.slice(0, 200)) {
      const short = f.text.length > 90 ? `${f.text.slice(0, 88)}…` : f.text;
      const show = f.text.trim() ? short : "(double space)";
      list.append(h("div", { class: "issue" },
        f.fix === undefined ? h("div", {}, short) : h("div", {}, h("del", {}, show), " → ", h("ins", {}, f.fix.trim() ? f.fix : "(one space)")),
        h("div", { class: "muted small" }, `${f.kind}: ${f.reason}`),
        f.fix === undefined
          ? h("button", { class: "btn", onclick: () => { d.close(); S.editor.chain().focus().setTextSelection(range(f)).scrollIntoView().run(); } }, "Show")
          : h("button", { class: "btn", onclick: () => apply([f]) }, "Fix")));
    }
    if (access.length) {
      list.append(h("div", { class: "pane-sub" }, "Accessibility"));
      for (const a of access) list.append(h("div", { class: "issue" }, h("div", {}, a)));
    }
  };
  const d = openDialog("Editor", list, [{ label: "Check with AI too", value: "ai" }, { label: "Close", value: "close", primary: true }], { width: 560 });
  draw();
  d.result.then((v) => {
    if (v === "ai") void grammarCheck();
  });
}

function withoutOverlaps(fs: Finding[]): Finding[] {
  const out: Finding[] = [];
  for (const f of fs) {
    const last = out[out.length - 1];
    if (!last || last.block !== f.block || last.to <= f.from) out.push(f);
  }
  return out;
}

function marksAt(pos: number) {
  return (S.editor.state.doc.nodeAt(pos)?.marks ?? []).map((m) => m.toJSON());
}

// ---------- footnotes and picture descriptions ----------

function textPrompt(title: string, label: string, value: string, extra: { label: string; value: string }[] = []) {
  const input = h("textarea", { class: "ai-input", rows: "3" });
  input.value = value;
  const d = openDialog(title, h("label", { class: "field" }, h("span", {}, label), input), [...extra, { label: "Cancel", value: "cancel" }, { label: "OK", value: "ok", primary: true }], { width: 440 });
  return d.result.then((v) => ({ button: v, text: input.value.trim() }));
}

export async function newFootnote() {
  if (S.editor.isActive("codeBlock")) return toast("Footnotes can't go in a code block.");
  const r = await textPrompt("Insert Footnote", "Footnote text", "");
  if (r.button === "ok" && r.text) S.editor.chain().focus().insertFootnote(r.text).run();
}

/** Edits the selected footnote, or the one whose line at the end of the document was clicked. */
export async function editFootnote(row?: HTMLElement) {
  let pos = -1;
  if (row?.dataset.fn) {
    let i = 0;
    S.editor.state.doc.descendants((n, p) => {
      if (n.type.name === "footnote" && i++ === +row.dataset.fn!) pos = p;
    });
  } else if (S.editor.isActive("footnote")) pos = S.editor.state.selection.from;
  const node = pos >= 0 ? S.editor.state.doc.nodeAt(pos) : null;
  if (!node) return toast("Click a footnote number to edit it.");
  const r = await textPrompt("Edit Footnote", "Footnote text", node.attrs.text, [{ label: "Delete", value: "delete" }]);
  if (r.button === "delete" || (r.button === "ok" && !r.text)) S.editor.chain().focus().deleteRange({ from: pos, to: pos + 1 }).run();
  else if (r.button === "ok") S.editor.commands.command(({ tr }) => { tr.setNodeMarkup(pos, undefined, { ...node.attrs, text: r.text }); return true; });
}

export async function editAltText() {
  const type = ["image", "chart", "shape"].find((t) => S.editor.isActive(t));
  if (!type) return toast("Click a picture first.");
  const r = await textPrompt("Alt Text", "Describe the picture for someone who can't see it", S.editor.getAttributes(type).alt ?? "");
  if (r.button === "ok") S.editor.chain().focus().updateAttributes(type, { alt: r.text }).run();
}
