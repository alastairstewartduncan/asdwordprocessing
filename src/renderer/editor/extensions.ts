// Custom editor nodes and marks: page breaks, table of contents, comments and tracked changes.
import { Extension, Mark, Node, mergeAttributes } from "@tiptap/core";
import { Plugin, PluginKey, TextSelection, type EditorState, type Transaction } from "@tiptap/pm/state";
import { Mapping, ReplaceStep } from "@tiptap/pm/transform";
import type { EditorView } from "@tiptap/pm/view";
import { collectHeadings, type TocItem } from "../doc/model";

declare module "@tiptap/core" {
  interface Commands<ReturnType> {
    pageBreak: { setPageBreak: () => ReturnType };
    tableOfContents: { insertTableOfContents: (items?: TocItem[]) => ReturnType; refreshTableOfContents: (items?: TocItem[]) => ReturnType };
    comment: {
      addComment: (attrs: { id: string; author: string; text: string }) => ReturnType;
      removeComment: (id: string) => ReturnType;
      updateComment: (id: string, text: string) => ReturnType;
    };
    trackChanges: {
      setTrackChanges: (on: boolean) => ReturnType;
      acceptChange: (pos?: number) => ReturnType;
      rejectChange: (pos?: number) => ReturnType;
      acceptAllChanges: () => ReturnType;
      rejectAllChanges: () => ReturnType;
    };
  }
}

export const PageBreak = Node.create({
  name: "pageBreak",
  group: "block",
  atom: true,
  selectable: true,
  parseHTML() {
    return [
      { tag: "div[data-page-break]" },
      { tag: "br[style*='page-break-before']" },
      { tag: "div[style*='page-break-after']" },
    ];
  },
  renderHTML({ HTMLAttributes }) {
    return ["div", mergeAttributes(HTMLAttributes, { "data-page-break": "", class: "page-break", style: "page-break-after: always; break-after: page;" })];
  },
  addCommands() {
    return {
      setPageBreak:
        () =>
        ({ chain }) =>
          chain().insertContent([{ type: this.name }, { type: "paragraph" }]).run(),
    };
  },
  addKeyboardShortcuts() {
    return { "Mod-Enter": () => this.editor.commands.setPageBreak() };
  },
});

export const TableOfContents = Node.create({
  name: "tableOfContents",
  group: "block",
  atom: true,
  selectable: true,
  addAttributes() {
    return {
      items: {
        default: [],
        parseHTML: (el) => {
          try {
            return JSON.parse(el.getAttribute("data-items") || "[]");
          } catch {
            return [];
          }
        },
        renderHTML: (attrs) => ({ "data-items": JSON.stringify(attrs.items ?? []) }),
      },
    };
  },
  parseHTML() {
    return [{ tag: "nav[data-toc]" }];
  },
  renderHTML({ node, HTMLAttributes }) {
    const items: TocItem[] = node.attrs.items ?? [];
    return [
      "nav",
      mergeAttributes(HTMLAttributes, { "data-toc": "", class: "toc" }),
      ["div", { class: "toc-title" }, "Contents"],
      ...(items.length
        ? items.map((it, i) => ["div", { class: `toc-item toc-l${it.level}`, "data-toc-i": String(i) }, ["span", { class: "toc-text" }, it.text], ["span", { class: "toc-page" }, it.page ? String(it.page) : ""]])
        : [["div", { class: "toc-empty" }, "Add headings, then choose References ▸ Update Table."]]),
    ] as never;
  },
  addCommands() {
    return {
      insertTableOfContents:
        (items) =>
        ({ editor, chain }) =>
          chain().insertContent({ type: this.name, attrs: { items: items ?? collectHeadings(editor.getJSON()) } }).run(),
      refreshTableOfContents:
        (given) =>
        ({ editor, tr, dispatch }) => {
          const items = given ?? collectHeadings(editor.getJSON());
          let found = false;
          tr.doc.descendants((n, pos) => {
            if (n.type.name === this.name) {
              found = true;
              tr.setNodeMarkup(pos, undefined, { items });
            }
          });
          if (found && dispatch) dispatch(tr);
          return found;
        },
    };
  },
});

export const Comment = Mark.create({
  name: "comment",
  inclusive: false,
  excludes: "",
  addAttributes() {
    return {
      id: { default: null, parseHTML: (el) => el.getAttribute("data-comment-id"), renderHTML: (a) => ({ "data-comment-id": a.id }) },
      author: { default: "", parseHTML: (el) => el.getAttribute("data-author") ?? "", renderHTML: (a) => ({ "data-author": a.author }) },
      date: { default: "", parseHTML: (el) => el.getAttribute("data-date") ?? "", renderHTML: (a) => ({ "data-date": a.date }) },
      text: { default: "", parseHTML: (el) => el.getAttribute("data-text") ?? "", renderHTML: (a) => ({ "data-text": a.text, title: `${a.author}: ${a.text}` }) },
    };
  },
  parseHTML() {
    return [{ tag: "span[data-comment-id]" }];
  },
  renderHTML({ HTMLAttributes }) {
    return ["span", mergeAttributes(HTMLAttributes, { class: "comment-mark" }), 0];
  },
  addCommands() {
    return {
      addComment:
        (attrs) =>
        ({ commands }) =>
          commands.setMark(this.name, { ...attrs, date: new Date().toISOString() }),
      removeComment:
        (id) =>
        ({ tr, dispatch, state }) => {
          const type = state.schema.marks.comment;
          state.doc.descendants((n, pos) => {
            n.marks.forEach((m) => {
              if (m.type === type && m.attrs.id === id) tr.removeMark(pos, pos + n.nodeSize, m);
            });
          });
          dispatch?.(tr);
          return true;
        },
      updateComment:
        (id, text) =>
        ({ tr, dispatch, state }) => {
          const type = state.schema.marks.comment;
          state.doc.descendants((n, pos) => {
            n.marks.forEach((m) => {
              if (m.type === type && m.attrs.id === id) {
                tr.removeMark(pos, pos + n.nodeSize, m);
                tr.addMark(pos, pos + n.nodeSize, type.create({ ...m.attrs, text }));
              }
            });
          });
          dispatch?.(tr);
          return true;
        },
    };
  },
});

const changeAttrs = () => ({
  author: { default: "", parseHTML: (el: HTMLElement) => el.getAttribute("data-author") ?? "", renderHTML: (a: Record<string, string>) => ({ "data-author": a.author }) },
  date: { default: "", parseHTML: (el: HTMLElement) => el.getAttribute("data-date") ?? "", renderHTML: (a: Record<string, string>) => ({ "data-date": a.date, title: `${a.author} – ${a.date ? new Date(a.date).toLocaleString("en-GB") : ""}` }) },
});

export const Insertion = Mark.create({
  name: "insertion",
  inclusive: true,
  excludes: "deletion",
  addAttributes: changeAttrs,
  // Ahead of Underline and Strikethrough, which also read these tags.
  parseHTML: () => [{ tag: "ins[data-author]", priority: 100 }],
  renderHTML: ({ HTMLAttributes }) => ["ins", mergeAttributes(HTMLAttributes, { class: "tc-ins" }), 0],
});

export const Deletion = Mark.create({
  name: "deletion",
  inclusive: false,
  excludes: "insertion",
  addAttributes: changeAttrs,
  parseHTML: () => [{ tag: "del[data-author]", priority: 100 }],
  renderHTML: ({ HTMLAttributes }) => ["del", mergeAttributes(HTMLAttributes, { class: "tc-del" }), 0],
});

// ---------- Track changes ----------

export const trackKey = new PluginKey<{ on: boolean }>("trackChanges");
const SKIP = "tc-skip";

export interface TrackOptions {
  getAuthor: () => string;
}

/** Marks a range as deleted, really removing any part that is itself a tracked insertion. */
function trackDelete(state: EditorState, tr: Transaction, from: number, to: number, author: string): number {
  const del = state.schema.marks.deletion;
  const ins = state.schema.marks.insertion;
  const date = new Date().toISOString();
  const removals: [number, number][] = [];
  state.doc.nodesBetween(from, to, (node, pos) => {
    if (!node.isText) return;
    const s = Math.max(from, pos);
    const e = Math.min(to, pos + node.nodeSize);
    if (ins.isInSet(node.marks)) removals.push([s, e]);
    else if (!del.isInSet(node.marks)) tr.addMark(s, e, del.create({ author, date }));
  });
  let removed = 0;
  for (const [s, e] of removals.reverse()) {
    tr.delete(s, e);
    if (s < from + (to - from)) removed += e - s;
  }
  return removed;
}

export const TrackChanges = Extension.create<TrackOptions>({
  name: "trackChanges",
  addOptions() {
    return { getAuthor: () => "Author" };
  },
  addCommands() {
    const resolveChange = (accept: boolean, pos?: number) =>
      ({ state, tr, dispatch }: { state: EditorState; tr: Transaction; dispatch?: (tr: Transaction) => void }) => {
        const ins = state.schema.marks.insertion;
        const del = state.schema.marks.deletion;
        const from = pos ?? state.selection.from;
        const to = pos ?? state.selection.to;
        // Expand to the whole change run around the cursor.
        const ranges: { from: number; to: number; kind: "ins" | "del" }[] = [];
        state.doc.nodesBetween(Math.max(0, from - 1), Math.min(state.doc.content.size, to + 1), (node, p) => {
          if (!node.isText) return;
          if (ins.isInSet(node.marks)) ranges.push({ from: p, to: p + node.nodeSize, kind: "ins" });
          if (del.isInSet(node.marks)) ranges.push({ from: p, to: p + node.nodeSize, kind: "del" });
        });
        if (!ranges.length) return false;
        tr.setMeta(SKIP, true);
        for (const r of ranges.sort((a, b) => b.from - a.from)) {
          const keep = (r.kind === "ins") === accept;
          if (keep) tr.removeMark(r.from, r.to, r.kind === "ins" ? ins : del);
          else tr.delete(r.from, r.to);
        }
        dispatch?.(tr);
        return true;
      };
    const resolveAll = (accept: boolean) =>
      ({ state, tr, dispatch }: { state: EditorState; tr: Transaction; dispatch?: (tr: Transaction) => void }) => {
        const ins = state.schema.marks.insertion;
        const del = state.schema.marks.deletion;
        const ranges: { from: number; to: number; kind: "ins" | "del" }[] = [];
        state.doc.descendants((node, p) => {
          if (!node.isText) return;
          if (ins.isInSet(node.marks)) ranges.push({ from: p, to: p + node.nodeSize, kind: "ins" });
          if (del.isInSet(node.marks)) ranges.push({ from: p, to: p + node.nodeSize, kind: "del" });
        });
        tr.setMeta(SKIP, true);
        for (const r of ranges.sort((a, b) => b.from - a.from)) {
          const keep = (r.kind === "ins") === accept;
          if (keep) tr.removeMark(r.from, r.to, r.kind === "ins" ? ins : del);
          else tr.delete(r.from, r.to);
        }
        dispatch?.(tr);
        return true;
      };
    return {
      setTrackChanges:
        (on) =>
        ({ tr, dispatch }) => {
          dispatch?.(tr.setMeta(trackKey, { on }));
          return true;
        },
      acceptChange: (pos) => resolveChange(true, pos),
      rejectChange: (pos) => resolveChange(false, pos),
      acceptAllChanges: () => resolveAll(true),
      rejectAllChanges: () => resolveAll(false),
    };
  },
  addProseMirrorPlugins() {
    const getAuthor = this.options.getAuthor;
    const isOn = (state: EditorState) => trackKey.getState(state)?.on ?? false;

    const handleDelete = (view: EditorView, dir: -1 | 1): boolean => {
      const { state } = view;
      if (!isOn(state)) return false;
      const { from, to, empty } = state.selection;
      let a = from;
      let b = to;
      if (empty) {
        if (dir < 0) {
          if (from <= 1 || !state.doc.resolve(from).parent.isTextblock || state.doc.resolve(from).parentOffset === 0) return false;
          a = from - 1;
        } else {
          const $f = state.doc.resolve(from);
          if ($f.parentOffset >= $f.parent.content.size) return false;
          b = from + 1;
        }
      }
      const tr = state.tr.setMeta(SKIP, true);
      const removed = trackDelete(state, tr, a, b, getAuthor());
      const cursor = dir < 0 ? a : b - removed;
      tr.setSelection(TextSelection.create(tr.doc, Math.min(Math.max(0, cursor), tr.doc.content.size)));
      view.dispatch(tr);
      return true;
    };

    return [
      new Plugin<{ on: boolean }>({
        key: trackKey,
        state: {
          init: () => ({ on: false }),
          apply: (tr, value) => (tr.getMeta(trackKey) as { on: boolean } | undefined) ?? value,
        },
        props: {
          handleTextInput(view, from, to, text) {
            const { state } = view;
            if (!isOn(state)) return false;
            const author = getAuthor();
            const tr = state.tr.setMeta(SKIP, true);
            let insertAt = to;
            if (from < to) insertAt = to - trackDelete(state, tr, from, to, author);
            const ins = state.schema.marks.insertion.create({ author, date: new Date().toISOString() });
            const marks = (state.storedMarks ?? state.doc.resolve(from).marks()).filter((m) => m.type.name !== "deletion");
            tr.insert(insertAt, state.schema.text(text, [...marks.filter((m) => m.type.name !== "insertion"), ins]));
            tr.setSelection(TextSelection.create(tr.doc, insertAt + text.length));
            view.dispatch(tr);
            return true;
          },
          handleKeyDown(view, event) {
            if (event.key === "Backspace") return handleDelete(view, -1);
            if (event.key === "Delete") return handleDelete(view, 1);
            return false;
          },
        },
        // Pasted or otherwise inserted text is marked as an insertion while tracking is on.
        appendTransaction(trs, _old, state) {
          if (!isOn(state)) return null;
          const relevant = trs.filter((t) => t.docChanged && !t.getMeta(SKIP) && !t.getMeta("history$") && !t.getMeta(trackKey));
          if (!relevant.length) return null;
          const ins = state.schema.marks.insertion;
          const mark = ins.create({ author: getAuthor(), date: new Date().toISOString() });
          const tr = state.tr.setMeta(SKIP, true);
          let changed = false;
          for (const t of relevant) {
            const k = trs.indexOf(t);
            const later = new Mapping(trs.slice(k + 1).flatMap((x) => x.mapping.maps));
            t.steps.forEach((step, i) => {
              if (!(step instanceof ReplaceStep)) return;
              const map = new Mapping([...t.mapping.slice(i + 1).maps, ...later.maps]);
              step.getMap().forEach((_os, _oe, ns, ne) => {
                if (ne > ns) {
                  const a = map.map(ns, -1);
                  const b = map.map(ne, 1);
                  if (b > a) {
                    tr.addMark(a, Math.min(b, tr.doc.content.size), mark);
                    changed = true;
                  }
                }
              });
            });
          }
          return changed ? tr : null;
        },
      }),
    ];
  },
});
