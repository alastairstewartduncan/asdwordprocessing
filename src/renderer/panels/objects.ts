// Dialogs for equations, charts, shapes and header pictures.
import { NodeSelection } from "@tiptap/pm/state";
import { S } from "../state";
import { CHART_KINDS, SHAPES, chartSvg, defaultShape, isLine, shapeSvg, svgUrl, type ChartData, type ChartKind, type ShapeData, type ShapeKind } from "../doc/graphics";
import { latexError, latexToMathml } from "../doc/math";
import { parseCsv } from "../features/text-tools";
import { h, openDialog, popupMenu, toast } from "../ui/dom";

const selected = (type: string) => {
  const sel = S.editor.state.selection;
  return sel instanceof NodeSelection && sel.node.type.name === type ? sel.node : null;
};
const field = (label: string, el: HTMLElement, style = "") => h("label", { class: "field", style }, h("span", {}, label), el);
const option = (value: string, text: string, on: boolean) => h("option", { value, selected: on }, text);

// ---------- equations ----------

const PIECES: [string, string][] = [
  ["\\frac{a}{b}", "\\frac{▢}{▢}"], ["x^2", "^{▢}"], ["x_i", "_{▢}"], ["\\sqrt{x}", "\\sqrt{▢}"], ["\\sqrt[n]{x}", "\\sqrt[▢]{▢}"],
  ["\\sum_{i}^{n}", "\\sum_{▢}^{▢} "], ["\\int_a^b", "\\int_{▢}^{▢} "], ["\\left(x\\right)", "\\left(▢\\right)"], ["\\begin{pmatrix}a&b\\\\c&d\\end{pmatrix}", "\\begin{pmatrix}▢ & ▢ \\\\ ▢ & ▢\\end{pmatrix}"],
  ["\\bar{x}", "\\overline{▢}"], ["\\vec{v}", "\\vec{▢}"], ["\\lim_{x\\to 0}", "\\lim_{▢ \\to ▢} "],
  ...["\\times", "\\div", "\\pm", "\\cdot", "\\ne", "\\approx", "\\le", "\\ge", "\\to", "\\infty", "\\degree", "\\pi", "\\alpha", "\\beta", "\\gamma", "\\delta", "\\theta", "\\lambda", "\\mu", "\\sigma", "\\omega", "\\Delta", "\\Sigma", "\\Omega", "\\partial"].map((s): [string, string] => [s, `${s} `]),
];
const EXAMPLES: [string, string][] = [
  ["Quadratic formula", "x = \\frac{-b \\pm \\sqrt{b^2 - 4ac}}{2a}"], ["Pythagoras", "a^2 + b^2 = c^2"], ["Area of a circle", "A = \\pi r^2"],
  ["Mean", "\\bar{x} = \\frac{1}{n} \\sum_{i=1}^{n} x_i"], ["Compound interest", "A = P\\left(1 + \\frac{r}{n}\\right)^{nt}"],
];

export async function equationDialog() {
  const node = selected("equation");
  const input = h("textarea", { class: "ai-input eq-input", rows: "3", spellcheck: "false", placeholder: "Click the buttons below, or type something like a^2 + b^2 = c^2" });
  input.value = node?.attrs.latex ?? "";
  const view = h("div", { class: "eq-preview" });
  const note = h("p", { class: "muted small", role: "status" });
  const empty = S.editor.state.selection.$from.parent.content.size === 0;
  const own = h("input", { type: "checkbox", checked: node ? node.attrs.display : empty });
  const show = () => {
    const v = input.value.trim();
    const err = v ? (/▢/.test(v) ? "Fill in the empty boxes (▢)." : latexError(v)) : null;
    view.innerHTML = v ? latexToMathml(v, own.checked) : "";
    note.textContent = err ?? "";
    return !!v && !err;
  };
  const nextGap = (from: number) => {
    const at = input.value.indexOf("▢", from);
    if (at >= 0) input.setSelectionRange(at, at + 1);
    return at >= 0;
  };
  const insert = (code: string) => {
    const start = input.selectionStart, sel = input.value.slice(start, input.selectionEnd);
    // The chosen text goes into the first gap.
    const text = sel && sel !== "▢" ? code.replace("▢", () => sel) : code;
    input.setRangeText(text, start, input.selectionEnd, "end");
    nextGap(start);
    input.focus();
    show();
  };
  input.addEventListener("input", show);
  input.addEventListener("keydown", (e) => {
    if (e.key === "Tab" && !e.shiftKey && (nextGap(input.selectionEnd) || nextGap(0))) e.preventDefault();
  });
  own.addEventListener("change", show);
  const example = h("select", { class: "input" }, option("", "Start from an example…", true), ...EXAMPLES.map(([n, l]) => option(l, n, false)));
  example.addEventListener("change", () => { if (example.value) input.value = example.value; example.value = ""; show(); });
  const d = openDialog(node ? "Edit Equation" : "Insert Equation", [
    view, note, input,
    h("div", { class: "eq-pieces" }, ...PIECES.map(([look, code]) => {
      const b = h("button", { class: "eq-piece", type: "button", title: look.replace(/^\\/, ""), onclick: () => insert(code) });
      b.innerHTML = latexToMathml(look);
      return b;
    })),
    h("p", { class: "muted small" }, "Press Tab to jump to the next empty box."),
    h("div", { class: "row gap" }, example, h("label", { class: "check" }, own, " Large, on its own line")),
  ], [{ label: "Cancel", value: "cancel" }, { label: node ? "Save" : "Insert", value: "ok", primary: true }], { width: 560, onButton: (v) => v !== "ok" || show() });
  setTimeout(() => input.focus(), 0);
  show();
  if ((await d.result) !== "ok") return;
  const attrs = { latex: input.value.trim(), display: own.checked };
  const chain = S.editor.chain().focus();
  if (node) chain.updateAttributes("equation", attrs).run();
  else if (own.checked && empty) chain.insertEquation(attrs.latex, true).setTextAlign("center").run();
  else chain.insertEquation(attrs.latex, own.checked).run();
}

// ---------- charts ----------

const SAMPLE: ChartData = {
  kind: "column", title: "Sales by quarter", labels: ["Q1", "Q2", "Q3", "Q4"],
  series: [{ name: "2025", values: [12, 19, 15, 22] }, { name: "2026", values: [16, 21, 24, 27] }],
};

/** Reads a table of numbers as people write them: "£1,200", "45%", "(30)". */
export function toNumber(s: string): number {
  const t = s.trim();
  const n = Number(t.replace(/[£$€¥,%\s()]/g, ""));
  return isFinite(n) ? (/^\(.*\)$/.test(t) ? -n : n) : 0;
}

/** The table the cursor is in, as chart data, when it has labels down the side and numbers beside them. */
function chartFromTable(): ChartData | null {
  const { $from } = S.editor.state.selection;
  for (let i = $from.depth; i > 0; i--) {
    const t = $from.node(i);
    if (t.type.name !== "table") continue;
    const rows: string[][] = [];
    t.forEach((r) => { const line: string[] = []; r.forEach((c) => { line.push(c.textContent.trim()); }); rows.push(line); });
    return fromRows(rows, "");
  }
  return null;
}

function fromRows(rows: string[][], title: string): ChartData | null {
  if (rows.length < 2 || rows[0].length < 2) return null;
  const [head, ...body] = rows;
  if (!body.some((r) => r.slice(1).some((v) => /\d/.test(v)))) return null;
  return { kind: "column", title, labels: body.map((r) => r[0] ?? ""), series: head.slice(1).map((name, i) => ({ name, values: body.map((r) => toNumber(r[i + 1] ?? "")) })) };
}

export async function chartDialog() {
  const node = selected("chart");
  const table = node ? null : chartFromTable();
  let data: ChartData = structuredClone(node ? node.attrs.data : table ?? SAMPLE);
  const kind = h("select", { class: "input" }, ...CHART_KINDS.map((k) => option(k.id, k.name, k.id === data.kind)));
  const title = h("input", { class: "input", value: data.title, placeholder: "No title" });
  const stacked = h("input", { type: "checkbox", checked: !!data.stacked });
  const grid = h("div", { class: "chart-grid" });
  const view = h("img", { class: "chart-preview", alt: "Preview" });
  const W = node?.attrs.width ?? 480, H = node?.attrs.height ?? 288;
  const show = () => {
    data.kind = kind.value as ChartKind;
    data.title = title.value.trim();
    if (stacked.checked) data.stacked = true; else delete data.stacked;
    view.src = svgUrl(chartSvg(data, W, H));
  };
  const cell = (value: string, set: (v: string) => void, label: string, cls = "") => {
    const i = h("input", { class: `cg ${cls}`, value, "aria-label": label });
    i.addEventListener("input", () => { set(i.value); show(); });
    return i;
  };
  const draw = () => {
    grid.replaceChildren(h("table", {},
      h("tr", {}, h("td", {}), ...data.series.map((s, i) => h("td", {}, cell(s.name, (v) => (s.name = v), `Name of series ${i + 1}`, "head")))),
      ...data.labels.map((l, r) => h("tr", {}, h("td", {}, cell(l, (v) => (data.labels[r] = v), `Label ${r + 1}`, "head")),
        ...data.series.map((s, i) => h("td", {}, cell(String(s.values[r]), (v) => (s.values[r] = toNumber(v)), `${s.name || `Series ${i + 1}`}, ${l || `row ${r + 1}`}`)))))));
    show();
  };
  grid.addEventListener("paste", (e) => {
    // A block copied from Excel fills the whole table.
    const text = e.clipboardData?.getData("text/plain") ?? "";
    if (!/\t/.test(text)) return;
    const next = fromRows(parseCsv(text.trim(), "\t"), title.value);
    if (!next) return;
    e.preventDefault();
    data = { ...next, kind: kind.value as ChartKind };
    draw();
  });
  const small = (label: string, run: () => void) => h("button", { class: "btn small", type: "button", onclick: () => { run(); draw(); } }, label);
  for (const el of [kind, title, stacked]) el.addEventListener("input", show);
  draw();
  const d = openDialog(node ? "Edit Chart" : "Insert Chart", [
    h("div", { class: "chart-dlg" },
      h("div", {},
        h("div", { class: "grid2" }, field("Type", kind), field("Title", title)),
        grid,
        h("div", { class: "row gap", style: "flex-wrap:wrap" },
          small("Add row", () => { data.labels.push(""); data.series.forEach((s) => s.values.push(0)); }),
          small("Remove row", () => { if (data.labels.length > 1) { data.labels.pop(); data.series.forEach((s) => s.values.pop()); } }),
          small("Add series", () => data.series.push({ name: `Series ${data.series.length + 1}`, values: data.labels.map(() => 0) })),
          small("Remove series", () => { if (data.series.length > 1) data.series.pop(); })),
        h("label", { class: "check" }, stacked, " Stack the series"),
        h("p", { class: "muted small" }, table ? "Filled in from your table." : "You can paste cells straight from Excel into the table.")),
      view),
  ], [{ label: "Cancel", value: "cancel" }, { label: node ? "Save" : "Insert", value: "ok", primary: true }], { width: 820 });
  if ((await d.result) !== "ok") return;
  show();
  if (node) S.editor.chain().focus().updateAttributes("chart", { data }).run();
  else {
    // A chart made from a table goes after the table, not inside it.
    const { $from } = S.editor.state.selection;
    const depth = table ? Array.from({ length: $from.depth }, (_x, i) => i + 1).find((i) => $from.node(i).type.name === "table") : undefined;
    const chain = S.editor.chain().focus();
    if (depth) chain.insertContentAt($from.after(depth), { type: "chart", attrs: { data, width: W, height: H, align: "center" } }).run();
    else chain.insertChart(data, W, H).run();
  }
}

// ---------- shapes ----------

export function shapesMenu(anchor: HTMLElement) {
  const grid = h("div", { class: "shape-grid" });
  const menu = popupMenu(anchor, [grid]);
  for (const s of SHAPES)
    grid.append(h("button", { class: "shape-btn", title: s.name, "aria-label": s.name, onclick: () => { menu.remove(); insertShape(s.id); } },
      h("img", { alt: "", src: svgUrl(shapeSvg({ ...defaultShape(s.id), lineWidth: 1 }, 30, isLine(s.id) ? 12 : 24)) })));
}

export function insertShape(kind: ShapeKind) {
  const s = SHAPES.find((x) => x.id === kind)!;
  S.editor.chain().focus().insertShape(defaultShape(kind), s.width, s.height).run();
  toast("Double-click the shape to add text or change its colours.");
}

export async function shapeDialog() {
  const node = selected("shape");
  if (!node) return toast("Click a shape first.");
  const s: ShapeData = structuredClone(node.attrs.data);
  const line = isLine(s.kind);
  const text = h("textarea", { class: "ai-input", rows: "3" });
  text.value = s.text;
  const kind = h("select", { class: "input" }, ...SHAPES.map((x) => option(x.id, x.name, x.id === s.kind)));
  const width = h("input", { class: "input", type: "number", min: "0.25", max: "50", step: "0.25", value: String(s.lineWidth) });
  const size = h("input", { class: "input", type: "number", min: "4", max: "200", value: String(s.textSize) });
  const align = h("select", { class: "input" }, option("center", "Centre", s.textAlign === "center"), option("left", "Top left", s.textAlign === "left"));
  const color = (v: string | null, def: string) => {
    const on = h("input", { type: "checkbox", checked: v !== null });
    const c = h("input", { type: "color", value: v ?? def });
    c.addEventListener("input", () => (on.checked = true));
    return { el: h("div", { class: "row gap" }, on, c), get: () => (on.checked ? c.value : null) };
  };
  const fill = color(s.fill, "#dbe7f6"), edge = color(s.line, "#1f5aa6");
  const ink = h("input", { type: "color", value: s.textColor });
  const d = openDialog("Edit Shape", [
    ...(line ? [] : [field("Text", text)]),
    h("div", { class: "grid2" }, field("Shape", kind), field("Line width (pt)", width),
      ...(line ? [] : [field("Fill", fill.el)]), field("Line", edge.el),
      ...(line ? [] : [field("Text colour", ink), field("Text size (pt)", size), field("Text position", align)])),
  ], [{ label: "Cancel", value: "cancel" }, { label: "OK", value: "ok", primary: true }], { width: 460 });
  if ((await d.result) !== "ok") return;
  const data: ShapeData = {
    ...s, kind: kind.value as ShapeKind, text: text.value.trim(), fill: fill.get(), line: edge.get(), textColor: ink.value,
    lineWidth: Math.max(0.25, +width.value || 1), textSize: Math.max(4, +size.value || 11), textAlign: align.value === "left" ? "left" : "center",
  };
  S.editor.chain().focus().updateAttributes("shape", { data }).run();
}

/** Selects an equation, chart or shape from what's drawn on the page, and opens its dialog. */
export function editObjectAt(el: HTMLElement) {
  const { view, state } = S.editor;
  const at = view.posAtDOM(el.closest("[data-resize-container]") ?? el, 0);
  // Depending on the kind of node this is the place before it or just inside it.
  const pos = [at, at - 1].find((p) => p >= 0 && ["equation", "chart", "shape"].includes(state.doc.nodeAt(p)?.type.name ?? ""));
  if (pos === undefined) return;
  S.editor.commands.setNodeSelection(pos);
  editObject();
}

/** Opens the right dialog for the object that's selected. */
export function editObject(): boolean {
  if (selected("equation")) equationDialog();
  else if (selected("chart")) chartDialog();
  else if (selected("shape")) shapeDialog();
  else return false;
  return true;
}

export function wrapMenu(anchor: HTMLElement) {
  const type = ["image", "chart", "shape"].find((t) => S.editor.isActive(t));
  if (!type) return void toast("Click a picture, chart or shape first.");
  const now = S.editor.getAttributes(type).wrap ?? null;
  const item = (label: string, icon: string, wrap: "left" | "right" | null) => ({ label, icon, checked: now === wrap, run: () => { S.editor.chain().focus().setObjectWrap(wrap).run(); } });
  popupMenu(anchor, [
    item("On its own line", "AlignJustify", null),
    item("On the left, text beside it", "PanelLeft", "left"),
    item("On the right, text beside it", "PanelRight", "right"),
  ]);
}
