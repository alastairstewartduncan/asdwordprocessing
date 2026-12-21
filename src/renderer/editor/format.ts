// Paragraph formatting (indents, spacing, line spacing, styles), footnotes and table looks.
import { Extension, Mark, Node, mergeAttributes, type GlobalAttributes } from "@tiptap/core";
import { Plugin } from "@tiptap/pm/state";
import { Decoration, DecorationSet } from "@tiptap/pm/view";

/** Paragraph settings, in points. Null means "as the style says". */
export interface ParagraphFormat {
  indentLeft: number | null;
  indentRight: number | null;
  /** First line indent; negative is a hanging indent. */
  firstLine: number | null;
  spaceBefore: number | null;
  spaceAfter: number | null;
  /** A multiple such as "1.5" (as Word counts it), or an exact height such as "14pt". */
  lineSpacing: string | null;
  pageBreakBefore: boolean;
  /** Colour behind the paragraph, and of a line under it. */
  shade: string | null;
  lineBelow: string | null;
  styleName: "title" | "subtitle" | null;
}

declare module "@tiptap/core" {
  interface Commands<ReturnType> {
    paragraphFormat: {
      setParagraphFormat: (patch: Partial<ParagraphFormat>) => ReturnType;
      changeIndent: (deltaPt: number) => ReturnType;
      setImageAlign: (align: string) => ReturnType;
      setObjectWrap: (wrap: "left" | "right" | null) => ReturnType;
    };
    footnote: { insertFootnote: (text: string) => ReturnType };
  }
}

export const INDENT_STEP = 36;

/** A CSS length in points, or null. */
export function cssToPt(v: string | null | undefined): number | null {
  const m = /^(-?[\d.]+)(pt|px|cm|mm|in)?$/.exec((v ?? "").trim());
  if (!m) return null;
  const k = { pt: 1, px: 0.75, cm: 28.3465, mm: 2.83465, in: 72 }[m[2] ?? "px"]!;
  const n = parseFloat(m[1]) * k;
  return isFinite(n) ? Math.round(n * 100) / 100 : null;
}

const ptAttr = (cssName: string, prop: "marginLeft" | "marginRight" | "textIndent" | "marginTop" | "marginBottom") => ({
  default: null,
  parseHTML: (el: HTMLElement) => cssToPt(el.style[prop]),
  renderHTML: (a: Record<string, unknown>, value: unknown) => (value === null || value === undefined ? {} : { style: `${cssName}: ${value}pt` }),
});

const BLOCKS = ["paragraph", "heading"];
/** Things that can be aligned, resized and have text wrapped round them. */
export const OBJECTS = ["image", "chart", "shape"];

function parseLine(el: HTMLElement): string | null {
  const v = el.style.lineHeight;
  if (!v || v === "normal") return null;
  const own = /calc\(\s*([\d.]+)\s*\*\s*var/.exec(v) ?? /calc\(var\(.*\)\s*\*\s*([\d.]+)/.exec(v);
  if (own) return own[1];
  if (/%$/.test(v)) return String(Math.round(parseFloat(v)) / 100);
  if (/^[\d.]+$/.test(v)) return String(Math.round((parseFloat(v) / 1.2) * 100) / 100);
  const pt = cssToPt(v);
  return pt ? `${pt}pt` : null;
}

/** One attribute whose style text depends only on its own value. */
function styled(name: string, def: ReturnType<typeof ptAttr>) {
  return { [name]: { default: null, parseHTML: def.parseHTML, renderHTML: (a: Record<string, unknown>) => def.renderHTML(a, a[name]) } };
}

export const ParagraphFormatting = Extension.create({
  name: "paragraphFormat",
  priority: 50,
  addGlobalAttributes() {
    return [
      {
        types: BLOCKS,
        attributes: {
          ...styled("indentLeft", ptAttr("margin-left", "marginLeft")),
          ...styled("indentRight", ptAttr("margin-right", "marginRight")),
          ...styled("firstLine", ptAttr("text-indent", "textIndent")),
          ...styled("spaceBefore", ptAttr("margin-top", "marginTop")),
          ...styled("spaceAfter", ptAttr("margin-bottom", "marginBottom")),
          lineSpacing: {
            default: null,
            parseHTML: parseLine,
            renderHTML: (a: Record<string, unknown>) =>
              !a.lineSpacing ? {} : { style: `line-height: ${/pt$/.test(String(a.lineSpacing)) ? a.lineSpacing : `calc(${a.lineSpacing} * var(--lf, 1.2))`}` },
          },
          shade: {
            default: null,
            parseHTML: (el: HTMLElement) => el.getAttribute("data-shade"),
            renderHTML: (a: Record<string, unknown>) => (a.shade ? { "data-shade": a.shade, style: `background-color: ${a.shade}` } : {}),
          },
          lineBelow: {
            default: null,
            parseHTML: (el: HTMLElement) => el.getAttribute("data-line-below"),
            renderHTML: (a: Record<string, unknown>) => (a.lineBelow ? { "data-line-below": a.lineBelow, style: `border-bottom: 1px solid ${a.lineBelow}` } : {}),
          },
          pageBreakBefore: {
            default: false,
            keepOnSplit: false,
            parseHTML: (el: HTMLElement) => el.hasAttribute("data-break-before"),
            renderHTML: (a: Record<string, unknown>) => (a.pageBreakBefore ? { "data-break-before": "", style: "break-before: page" } : {}),
          },
        },
      },
      {
        types: ["paragraph"],
        attributes: {
          styleName: {
            default: null,
            keepOnSplit: false,
            parseHTML: (el: HTMLElement) => {
              const v = el.getAttribute("data-style");
              return v === "title" || v === "subtitle" ? v : null;
            },
            renderHTML: (a: Record<string, unknown>) => (a.styleName ? { "data-style": a.styleName } : {}),
          },
        },
      },
      {
        types: OBJECTS,
        attributes: {
          align: {
            default: null,
            parseHTML: (el: HTMLElement) => el.getAttribute("data-align"),
            renderHTML: (a: Record<string, unknown>) => (a.align ? { "data-align": a.align } : {}),
          },
          // The side it sits on while the text flows round it.
          wrap: {
            default: null,
            parseHTML: (el: HTMLElement) => {
              const v = el.getAttribute("data-wrap");
              return v === "left" || v === "right" ? v : null;
            },
            renderHTML: (a: Record<string, unknown>) => (a.wrap ? { "data-wrap": a.wrap } : {}),
          },
        },
      },
      {
        types: ["tableCell", "tableHeader"],
        attributes: {
          background: {
            default: null,
            parseHTML: (el: HTMLElement) => el.style.backgroundColor || null,
            renderHTML: (a: Record<string, unknown>) => (a.background ? { style: `background-color: ${a.background}` } : {}),
          },
        },
      },
      {
        types: ["table"],
        attributes: {
          borders: {
            default: true,
            parseHTML: (el: HTMLElement) => !el.hasAttribute("data-no-borders"),
            renderHTML: (a: Record<string, unknown>) => (a.borders === false ? { "data-no-borders": "" } : {}),
          },
        },
      },
    ] as GlobalAttributes;
  },
  addCommands() {
    return {
      setParagraphFormat:
        (patch) =>
        ({ tr, state, dispatch }) => {
          const { from, to } = state.selection;
          let hit = false;
          state.doc.nodesBetween(from, to, (n, pos) => {
            if (!BLOCKS.includes(n.type.name)) return;
            hit = true;
            const p: Partial<ParagraphFormat> = { ...patch };
            if (n.type.name === "heading") delete p.styleName;
            tr.setNodeMarkup(tr.mapping.map(pos), undefined, { ...n.attrs, ...p });
          });
          if (hit) dispatch?.(tr);
          return hit;
        },
      changeIndent:
        (delta) =>
        ({ tr, state, dispatch }) => {
          const { from, to } = state.selection;
          let hit = false;
          state.doc.nodesBetween(from, to, (n, pos) => {
            if (!BLOCKS.includes(n.type.name)) return;
            const next = Math.max(0, Math.round(((n.attrs.indentLeft ?? 0) + delta) * 100) / 100);
            if (next === (n.attrs.indentLeft ?? 0)) return;
            hit = true;
            tr.setNodeMarkup(pos, undefined, { ...n.attrs, indentLeft: next || null });
          });
          if (hit) dispatch?.(tr);
          return hit;
        },
      setImageAlign:
        (align) =>
        ({ commands, editor }) => {
          const type = OBJECTS.find((t) => editor.isActive(t));
          return !!type && commands.updateAttributes(type, { align, wrap: null });
        },
      setObjectWrap:
        (wrap) =>
        ({ commands, editor }) => {
          const type = OBJECTS.find((t) => editor.isActive(t));
          return !!type && commands.updateAttributes(type, { wrap });
        },
    };
  },
  addKeyboardShortcuts() {
    return {
      // Lists and tables handle Tab first (they have a higher priority).
      Tab: () => {
        const ed = this.editor;
        if (ed.isActive("table") || ed.isActive("listItem")) return true;
        const { empty, $from } = ed.state.selection;
        if (ed.isActive("codeBlock")) return ed.commands.insertContent("  ");
        if (!empty && !$from.sameParent(ed.state.selection.$to)) return ed.commands.changeIndent(INDENT_STEP);
        return ed.commands.command(({ tr, dispatch }) => {
          dispatch?.(tr.insertText("\t"));
          return true;
        });
      },
      "Shift-Tab": () => {
        const ed = this.editor;
        if (ed.isActive("table") || ed.isActive("listItem")) return true;
        ed.commands.changeIndent(-INDENT_STEP);
        return true;
      },
    };
  },
});

/** Small caps and all caps: the text itself is unchanged. */
export const Caps = Mark.create({
  name: "caps",
  addAttributes() {
    return {
      kind: {
        default: "all",
        parseHTML: (el) => el.getAttribute("data-caps") ?? "all",
        renderHTML: (a) => ({ "data-caps": a.kind, style: a.kind === "small" ? "font-variant-caps: small-caps" : "text-transform: uppercase" }),
      },
    };
  },
  parseHTML: () => [{ tag: "span[data-caps]" }],
  renderHTML: ({ HTMLAttributes }) => ["span", HTMLAttributes, 0],
});

// ---------- footnotes ----------

export const Footnote = Node.create({
  name: "footnote",
  group: "inline",
  inline: true,
  atom: true,
  selectable: true,
  addAttributes() {
    return {
      text: {
        default: "",
        parseHTML: (el) => el.getAttribute("data-footnote") ?? "",
        renderHTML: (a) => ({ "data-footnote": a.text, title: a.text }),
      },
    };
  },
  parseHTML: () => [{ tag: "sup[data-footnote]", priority: 100 }],
  renderHTML: ({ HTMLAttributes }) => ["sup", mergeAttributes(HTMLAttributes, { class: "footnote-ref" })],
  addCommands() {
    return {
      insertFootnote:
        (text) =>
        ({ chain, state }) =>
          chain().insertContentAt(state.selection.to, { type: "footnote", attrs: { text } }).run(),
    };
  },
  addProseMirrorPlugins() {
    // The notes themselves are listed after the last paragraph.
    return [
      new Plugin({
        props: {
          decorations(state) {
            const notes: string[] = [];
            state.doc.descendants((n) => {
              if (n.type.name === "footnote") notes.push(n.attrs.text);
            });
            if (!notes.length) return null;
            const build = () => {
              const box = document.createElement("div");
              box.className = "footnotes";
              box.contentEditable = "false";
              notes.forEach((t, i) => {
                const row = document.createElement("div");
                row.className = "footnote-row";
                row.dataset.fn = String(i);
                const num = document.createElement("sup");
                num.textContent = String(i + 1);
                row.append(num, ` ${t}`);
                box.append(row);
              });
              return box;
            };
            return DecorationSet.create(state.doc, [
              Decoration.widget(state.doc.content.size, build, { side: 1, key: `fn:${JSON.stringify(notes)}`, ignoreSelection: true }),
            ]);
          },
        },
      }),
    ];
  },
});
