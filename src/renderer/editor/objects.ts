// Equations, charts and shapes in the document.
import { Node, ResizableNodeView, mergeAttributes, type NodeViewRenderer } from "@tiptap/core";
import type { Node as PMNode } from "@tiptap/pm/model";
import { chartAlt, chartSvg, parseChart, parseShape, shapeSvg, svgUrl, isLine, type ChartData, type ShapeData } from "../doc/graphics";
import { latexToMathml } from "../doc/math";

declare module "@tiptap/core" {
  interface Commands<ReturnType> {
    objects: {
      insertEquation: (latex: string, display: boolean) => ReturnType;
      insertChart: (data: ChartData, width: number, height: number) => ReturnType;
      insertShape: (data: ShapeData, width: number, height: number) => ReturnType;
    };
  }
}

export const Equation = Node.create({
  name: "equation",
  group: "inline",
  inline: true,
  atom: true,
  selectable: true,
  addAttributes() {
    return {
      latex: { default: "", parseHTML: (el) => el.getAttribute("data-equation") ?? "", renderHTML: () => ({}) },
      /** Set large, on a line of its own. */
      display: { default: false, parseHTML: (el) => el.hasAttribute("data-display"), renderHTML: () => ({}) },
    };
  },
  parseHTML: () => [{ tag: "span[data-equation]", priority: 100 }],
  renderHTML({ node }) {
    const dom = document.createElement("span");
    dom.className = "equation";
    dom.setAttribute("data-equation", node.attrs.latex);
    if (node.attrs.display) dom.setAttribute("data-display", "");
    // Temml only makes MathML from what was typed; "trust" is off, so no links or styles.
    dom.innerHTML = latexToMathml(node.attrs.latex, node.attrs.display);
    if (node.attrs.display) dom.querySelector("math")?.setAttribute("display", "inline");
    return dom;
  },
  addCommands() {
    return {
      insertEquation:
        (latex, display) =>
        ({ chain }) => chain().insertContent({ type: "equation", attrs: { latex, display } }).run(),
    };
  },
});

const size = (v: unknown, d: number) => Math.round(Math.min(4000, Math.max(4, Number(v) || d)));

/** Charts and shapes are pictures drawn from their data, so every format that shows pictures shows them. */
function drawn<T>(name: "chart" | "shape", o: { parse: (json: string | null) => T; svg: (d: T, w: number, h: number) => string; alt: (d: T) => string; width: number; height: number }) {
  const attributes = (n: PMNode) => {
    const w = size(n.attrs.width, o.width), h = size(n.attrs.height, o.height);
    return { [`data-${name}`]: JSON.stringify(n.attrs.data), src: svgUrl(o.svg(n.attrs.data, w, h)), width: w, height: h, alt: n.attrs.alt || o.alt(n.attrs.data) };
  };
  return Node.create({
    name,
    group: "block",
    atom: true,
    draggable: true,
    addAttributes() {
      return {
        data: { default: o.parse(null), parseHTML: (el) => o.parse(el.getAttribute(`data-${name}`)), renderHTML: () => ({}) },
        width: { default: o.width, parseHTML: (el) => size(el.getAttribute("width"), o.width), renderHTML: () => ({}) },
        height: { default: o.height, parseHTML: (el) => size(el.getAttribute("height"), o.height), renderHTML: () => ({}) },
        alt: { default: "", parseHTML: (el) => { const v = el.getAttribute("alt") ?? ""; return v === o.alt(o.parse(el.getAttribute(`data-${name}`))) ? "" : v; }, renderHTML: () => ({}) },
      };
    },
    parseHTML: () => [{ tag: `img[data-${name}]`, priority: 100 }],
    renderHTML: ({ node, HTMLAttributes }) => ["img", mergeAttributes(HTMLAttributes, attributes(node))],
    addNodeView(): NodeViewRenderer {
      return ({ node, getPos, editor }) => {
        const el = document.createElement("img");
        el.draggable = false;
        let current = node;
        const show = (n: PMNode) => {
          for (const [k, v] of Object.entries(attributes(n))) el.setAttribute(k, String(v));
          for (const k of ["align", "wrap"]) n.attrs[k] ? el.setAttribute(`data-${k}`, n.attrs[k]) : el.removeAttribute(`data-${k}`);
          el.style.width = `${n.attrs.width}px`;
          el.style.height = "auto";
        };
        show(node);
        const view = new ResizableNodeView({
          element: el, node, editor, getPos,
          onResize: (w, h) => { el.style.width = `${w}px`; el.style.height = `${h}px`; },
          onCommit: (w, h) => {
            const pos = getPos();
            if (pos !== undefined) editor.chain().setNodeSelection(pos).updateAttributes(name, { width: Math.round(w), height: Math.round(h) }).run();
          },
          onUpdate: (n) => {
            if (n.type !== current.type) return false;
            if (!n.eq(current)) show(n);
            current = n;
            return true;
          },
          options: { directions: ["bottom-right", "bottom-left", "top-right", "top-left"], min: { width: 20, height: 8 }, preserveAspectRatio: false },
        });
        return view;
      };
    },
  });
}

export const ChartNode = drawn<ChartData>("chart", { parse: parseChart, svg: chartSvg, alt: chartAlt, width: 480, height: 288 }).extend({
  addCommands() {
    return { insertChart: (data, width, height) => ({ commands }) => commands.insertContent({ type: "chart", attrs: { data, width, height, align: "center" } }) };
  },
});
export const ShapeNode = drawn<ShapeData>("shape", { parse: parseShape, svg: shapeSvg, alt: (d) => d.text || (isLine(d.kind) ? "Line" : "Shape"), width: 200, height: 100 }).extend({
  addCommands() {
    return { insertShape: (data, width, height) => ({ commands }) => commands.insertContent({ type: "shape", attrs: { data, width, height } }) };
  },
});
