// Charts and shapes: what they hold, and how they're drawn (as SVG). Pure, so it also runs in tests.
import { escapeXml as esc } from "../io/style-utils";

export type ChartKind = "column" | "bar" | "line" | "area" | "pie" | "doughnut";
export interface ChartData {
  kind: ChartKind;
  title: string;
  labels: string[];
  series: { name: string; values: number[]; color?: string }[];
  stacked?: boolean;
}

export const CHART_KINDS: { id: ChartKind; name: string }[] = [
  { id: "column", name: "Column" }, { id: "bar", name: "Bar" }, { id: "line", name: "Line" },
  { id: "area", name: "Area" }, { id: "pie", name: "Pie" }, { id: "doughnut", name: "Doughnut" },
];
export const CHART_COLORS = ["#1f5aa6", "#e07b27", "#3f9b57", "#b8423f", "#7b5bb0", "#2b9aa8", "#c9a227", "#6b7785"];

export type ShapeKind =
  | "rect" | "roundRect" | "ellipse" | "triangle" | "diamond" | "hexagon" | "rightArrow" | "leftArrow" | "upArrow" | "downArrow"
  | "star5" | "wedgeRoundRectCallout" | "line" | "arrow";
export interface ShapeData {
  kind: ShapeKind;
  fill: string | null;
  line: string | null;
  /** Points. */
  lineWidth: number;
  text: string;
  textColor: string;
  /** Points. */
  textSize: number;
  textAlign: "left" | "center";
  /** For lines: runs from bottom left to top right. */
  flip?: boolean;
}

export const SHAPES: { id: ShapeKind; name: string; width: number; height: number }[] = [
  { id: "rect", name: "Rectangle", width: 200, height: 100 },
  { id: "roundRect", name: "Rounded rectangle", width: 200, height: 100 },
  { id: "ellipse", name: "Oval", width: 180, height: 110 },
  { id: "triangle", name: "Triangle", width: 140, height: 120 },
  { id: "diamond", name: "Diamond", width: 150, height: 120 },
  { id: "hexagon", name: "Hexagon", width: 160, height: 120 },
  { id: "rightArrow", name: "Arrow right", width: 180, height: 90 },
  { id: "leftArrow", name: "Arrow left", width: 180, height: 90 },
  { id: "upArrow", name: "Arrow up", width: 90, height: 150 },
  { id: "downArrow", name: "Arrow down", width: 90, height: 150 },
  { id: "star5", name: "Star", width: 130, height: 124 },
  { id: "wedgeRoundRectCallout", name: "Speech bubble", width: 200, height: 100 },
  { id: "line", name: "Line", width: 260, height: 12 },
  { id: "arrow", name: "Line with arrow", width: 260, height: 12 },
];
export const isLine = (k: ShapeKind) => k === "line" || k === "arrow";

export function defaultShape(kind: ShapeKind): ShapeData {
  return { kind, fill: isLine(kind) ? null : "#dbe7f6", line: "#1f5aa6", lineWidth: 1.5, text: "", textColor: "#1f1f1f", textSize: 11, textAlign: "center" };
}

export const svgUrl = (svg: string) => `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`;
const n1 = (n: number) => String(Math.round(n * 10) / 10);
const HEX = /^#[0-9a-f]{6}$/i;
const safeColor = (c: unknown, d: string) => (typeof c === "string" && HEX.test(c) ? c : d);

// ---------- reading values back from a document or a pasted page ----------

const str = (v: unknown, max = 500) => (typeof v === "string" ? v.slice(0, max) : "");

export function parseChart(json: string | null): ChartData {
  let v: Partial<ChartData> = {};
  try { v = JSON.parse(json ?? "") ?? {}; } catch { /* use an empty chart */ }
  const labels = Array.isArray(v.labels) ? v.labels.slice(0, 500).map((x) => str(String(x))) : [];
  return {
    kind: CHART_KINDS.some((k) => k.id === v.kind) ? v.kind! : "column",
    title: str(v.title),
    labels,
    series: (Array.isArray(v.series) ? v.series : []).slice(0, 50).map((s) => ({
      name: str(s?.name),
      values: labels.map((_l, i) => { const x = Number(s?.values?.[i]); return isFinite(x) ? x : 0; }),
      ...(typeof s?.color === "string" && HEX.test(s.color) ? { color: s.color } : {}),
    })),
    ...(v.stacked === true ? { stacked: true } : {}),
  };
}

export function parseShape(json: string | null): ShapeData {
  let v: Partial<ShapeData> = {};
  try { v = JSON.parse(json ?? "") ?? {}; } catch { /* use a plain shape */ }
  const d = defaultShape(SHAPES.some((s) => s.id === v.kind) ? v.kind! : "rect");
  const size = (x: unknown, def: number, max: number) => (typeof x === "number" && x > 0 && x <= max ? x : def);
  return {
    kind: d.kind,
    fill: v.fill === null ? null : safeColor(v.fill, d.fill ?? "#dbe7f6"),
    line: v.line === null ? null : safeColor(v.line, d.line!),
    lineWidth: size(v.lineWidth, d.lineWidth, 50),
    text: str(v.text, 5000),
    textColor: safeColor(v.textColor, d.textColor),
    textSize: size(v.textSize, d.textSize, 400),
    textAlign: v.textAlign === "left" ? "left" : "center",
    ...(v.flip === true ? { flip: true } : {}),
  };
}

// ---------- charts ----------

/** Round numbers for a value axis that covers lo to hi. */
export function axisTicks(lo: number, hi: number): number[] {
  lo = Math.min(0, lo);
  hi = Math.max(0, hi);
  if (lo === hi) hi = 1;
  const raw = (hi - lo) / 5;
  const mag = 10 ** Math.floor(Math.log10(raw));
  const step = [1, 2, 2.5, 5, 10].map((k) => k * mag).find((s) => s >= raw * 0.999)!;
  const out: number[] = [];
  for (let i = Math.floor(lo / step + 1e-9); i <= Math.ceil(hi / step - 1e-9); i++) out.push(Number((i * step).toPrecision(12)));
  return out;
}

const textWidth = (s: string, size: number) => {
  let w = 0;
  for (const c of s) w += /[ilj.,'|!:; ]/.test(c) ? 0.3 : /[mwMW@]/.test(c) ? 0.88 : /[A-Z]/.test(c) ? 0.67 : 0.53;
  return w * size;
};
const fit = (s: string, size: number, max: number) => {
  if (textWidth(s, size) <= max) return s;
  let t = s;
  while (t.length > 1 && textWidth(`${t}…`, size) > max) t = t.slice(0, -1);
  return `${t}…`;
};

export function chartSvg(c: ChartData, W: number, H: number): string {
  const out: string[] = [];
  const text = (x: number, y: number, s: string, o: { size?: number; anchor?: string; weight?: number; color?: string } = {}) =>
    out.push(`<text x="${n1(x)}" y="${n1(y)}" font-size="${o.size ?? 11}" text-anchor="${o.anchor ?? "middle"}"${o.weight ? ` font-weight="${o.weight}"` : ""} fill="${o.color ?? "#444444"}">${esc(s)}</text>`);
  const round = c.kind === "pie" || c.kind === "doughnut";
  const color = (i: number) => (!round && c.series[i]?.color) || CHART_COLORS[i % CHART_COLORS.length];
  let top = 10;
  if (c.title) {
    text(W / 2, 22, fit(c.title, 15, W - 20), { size: 15, weight: 600, color: "#222222" });
    top = 36;
  }

  // The key sits under the chart, on as many lines as it needs.
  const keys = round ? c.labels : c.series.length > 1 ? c.series.map((s, i) => s.name || `Series ${i + 1}`) : [];
  const lines: { name: string; i: number; w: number }[][] = [[]];
  keys.forEach((k, i) => {
    const name = fit(k, 11, W * 0.45);
    const w = textWidth(name, 11) + 28;
    let line = lines[lines.length - 1];
    if (line.length && line.reduce((a, x) => a + x.w, 0) + w > W - 16) lines.push((line = []));
    line.push({ name, i, w });
  });
  const shown = keys.length ? lines.slice(0, Math.max(1, Math.floor((H * 0.3) / 17))) : [];
  const keyTop = H - 8 - shown.length * 17;
  shown.forEach((line, li) => {
    let x = (W - line.reduce((a, k) => a + k.w, 0)) / 2 + 6;
    const y = keyTop + li * 17 + 12;
    for (const k of line) {
      out.push(`<rect x="${n1(x)}" y="${n1(y - 9)}" width="10" height="10" fill="${color(k.i)}"/>`);
      text(x + 15, y, k.name, { anchor: "start" });
      x += k.w;
    }
  });
  const bottom = (shown.length ? keyTop : H - 8) - 6;

  if (round) {
    const vals = c.labels.map((_l, i) => Math.max(0, c.series[0]?.values[i] ?? 0));
    const sum = vals.reduce((a, b) => a + b, 0);
    const r = Math.max(10, Math.min(W - 40, bottom - top) / 2 - 4);
    const cx = W / 2, cy = (top + bottom) / 2;
    const hole = c.kind === "doughnut" ? r * 0.55 : 0;
    let a = -Math.PI / 2;
    const at = (ang: number, rad: number) => `${n1(cx + Math.cos(ang) * rad)} ${n1(cy + Math.sin(ang) * rad)}`;
    vals.forEach((v, i) => {
      if (!sum || !v) return;
      const share = v / sum;
      // A whole circle can't be one arc, so stop just short.
      const b = a + Math.min(share, 0.99999) * Math.PI * 2;
      const big = share > 0.5 ? 1 : 0;
      out.push(`<path d="${hole ? `M${at(a, r)}A${n1(r)} ${n1(r)} 0 ${big} 1 ${at(b, r)}L${at(b, hole)}A${n1(hole)} ${n1(hole)} 0 ${big} 0 ${at(a, hole)}Z` : `M${n1(cx)} ${n1(cy)}L${at(a, r)}A${n1(r)} ${n1(r)} 0 ${big} 1 ${at(b, r)}Z`}" fill="${color(i)}" stroke="#ffffff" stroke-width="1.5"/>`);
      if (share >= 0.05) {
        const mid = (a + b) / 2, rr = hole ? (r + hole) / 2 : r * 0.68;
        text(cx + Math.cos(mid) * rr, cy + Math.sin(mid) * rr + 4, `${Math.round(share * 100)}%`, { color: "#ffffff", weight: 600 });
      }
      a = b;
    });
  } else {
    const n = Math.max(1, c.labels.length);
    const flat = c.kind === "bar";
    const stacked = !!c.stacked && c.kind !== "line";
    const sums = (sign: number) => c.labels.map((_l, i) => c.series.reduce((a, s) => a + (Math.sign(s.values[i]) === sign ? s.values[i] : 0), 0));
    const every = stacked ? [...sums(1), ...sums(-1)] : c.series.flatMap((s) => s.values);
    const ticks = axisTicks(Math.min(0, ...every), Math.max(0, ...every));
    const lo = ticks[0], hi = ticks[ticks.length - 1];
    const label = (v: number) => (Math.abs(v) >= 1e6 ? `${Number((v / 1e6).toPrecision(4))}M` : v.toLocaleString("en-GB", { maximumFractionDigits: 6 }));
    const left = 12 + (flat ? Math.min(W * 0.3, Math.max(20, ...c.labels.map((l) => textWidth(l, 11)))) : Math.max(...ticks.map((t) => textWidth(label(t), 11)))) + 6;
    const right = W - 14;
    const base = bottom - 18;
    const pos = (v: number) => (flat ? left + ((v - lo) / (hi - lo)) * (right - left) : base - ((v - lo) / (hi - lo)) * (base - top - 4));
    for (const t of ticks) {
      const p = n1(pos(t));
      out.push(flat ? `<path d="M${p} ${n1(top)}V${n1(base)}" stroke="${t === 0 ? "#8a8a8a" : "#e0e0e0"}"/>` : `<path d="M${n1(left)} ${p}H${n1(right)}" stroke="${t === 0 ? "#8a8a8a" : "#e0e0e0"}"/>`);
      if (flat) text(pos(t), base + 15, label(t));
      else text(left - 6, pos(t) + 4, label(t), { anchor: "end" });
    }
    const slot = (flat ? base - top : right - left) / n;
    const skip = flat ? Math.ceil(13 / slot) : Math.ceil(30 / slot);
    c.labels.forEach((l, i) => {
      if (i % skip) return;
      if (flat) text(left - 6, top + slot * (i + 0.5) + 4, fit(l, 11, left - 14), { anchor: "end" });
      else text(left + slot * (i + 0.5), base + 15, fit(l, 11, slot * skip - 4));
    });
    if (c.kind === "column" || flat) {
      const group = slot * 0.7;
      const w = group / (stacked ? 1 : Math.max(1, c.series.length));
      c.labels.forEach((_l, i) => {
        let up = 0, down = 0;
        c.series.forEach((s, si) => {
          const v = s.values[i];
          const from = stacked ? (v >= 0 ? up : down) : 0;
          if (v >= 0) up += v; else down += v;
          const a = pos(from), b = pos(from + v);
          const start = (flat ? top : left) + slot * i + (slot - group) / 2 + (stacked ? 0 : w * si);
          const size = Math.max(0.5, w - (stacked ? 0 : Math.min(2, w * 0.1)));
          out.push(flat
            ? `<rect x="${n1(Math.min(a, b))}" y="${n1(start)}" width="${n1(Math.abs(b - a))}" height="${n1(size)}" fill="${color(si)}"/>`
            : `<rect x="${n1(start)}" y="${n1(Math.min(a, b))}" width="${n1(size)}" height="${n1(Math.abs(b - a))}" fill="${color(si)}"/>`);
        });
      });
    } else {
      const x = (i: number) => left + slot * (i + 0.5);
      const under = c.labels.map(() => 0);
      c.series.forEach((s, si) => {
        const from = [...under];
        const vals = s.values.map((v, i) => (stacked ? (under[i] += v) : v));
        const path = vals.map((v, i) => `${i ? "L" : "M"}${n1(x(i))} ${n1(pos(v))}`).join("");
        if (c.kind === "area") out.push(`<path d="${path}${from.map((v, i) => `L${n1(x(i))} ${n1(pos(v))}`).reverse().join("")}Z" fill="${color(si)}" fill-opacity="${stacked ? 0.85 : 0.55}"/>`);
        else {
          out.push(`<path d="${path}" fill="none" stroke="${color(si)}" stroke-width="2.25" stroke-linejoin="round"/>`);
          vals.forEach((v, i) => out.push(`<circle cx="${n1(x(i))}" cy="${n1(pos(v))}" r="3" fill="${color(si)}"/>`));
        }
      });
    }
  }
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}" font-family="Calibri, 'Segoe UI', Roboto, Arial, sans-serif"><rect width="${W}" height="${H}" fill="#ffffff"/>${out.join("")}</svg>`;
}

/** What a chart shows, for people who can't see it. */
export function chartAlt(c: ChartData): string {
  const kind = CHART_KINDS.find((k) => k.id === c.kind)!.name;
  const first = c.series[0];
  const values = first && c.labels.length <= 12 ? `: ${c.labels.map((l, i) => `${l} ${first.values[i]}`).join(", ")}` : "";
  return `${kind} chart${c.title ? `, ${c.title}` : ""}${c.series.length > 1 ? ` (${c.series.map((s) => s.name).join(", ")})` : values}`;
}

// ---------- shapes ----------

/** The outline, using the same proportions as Word's own shapes. */
function outline(s: ShapeData, x: number, y: number, w: number, h: number): string {
  const min = Math.min(w, h);
  const poly = (...p: [number, number][]) => `M${p.map(([a, b]) => `${n1(x + a)} ${n1(y + b)}`).join("L")}Z`;
  switch (s.kind) {
    case "ellipse": return `M${n1(x)} ${n1(y + h / 2)}a${n1(w / 2)} ${n1(h / 2)} 0 1 1 ${n1(w)} 0a${n1(w / 2)} ${n1(h / 2)} 0 1 1 ${n1(-w)} 0Z`;
    case "triangle": return poly([w / 2, 0], [w, h], [0, h]);
    case "diamond": return poly([w / 2, 0], [w, h / 2], [w / 2, h], [0, h / 2]);
    case "hexagon": { const i = min * 0.25; return poly([i, 0], [w - i, 0], [w, h / 2], [w - i, h], [i, h], [0, h / 2]); }
    case "rightArrow": { const t = Math.min(w, min * 0.5); return poly([0, h / 4], [w - t, h / 4], [w - t, 0], [w, h / 2], [w - t, h], [w - t, h * 0.75], [0, h * 0.75]); }
    case "leftArrow": { const t = Math.min(w, min * 0.5); return poly([w, h / 4], [t, h / 4], [t, 0], [0, h / 2], [t, h], [t, h * 0.75], [w, h * 0.75]); }
    case "downArrow": { const t = Math.min(h, min * 0.5); return poly([w / 4, 0], [w / 4, h - t], [0, h - t], [w / 2, h], [w, h - t], [w * 0.75, h - t], [w * 0.75, 0]); }
    case "upArrow": { const t = Math.min(h, min * 0.5); return poly([w / 4, h], [w / 4, t], [0, t], [w / 2, 0], [w, t], [w * 0.75, t], [w * 0.75, h]); }
    case "star5": {
      const pts: [number, number][] = [];
      for (let i = 0; i < 10; i++) {
        const r = i % 2 ? 0.382 : 1, a = -Math.PI / 2 + (i * Math.PI) / 5;
        pts.push([w / 2 + (Math.cos(a) * r * w) / 2 / 0.951, h * 0.5528 + (Math.sin(a) * r * h) / 1.809]);
      }
      return poly(...pts);
    }
    case "roundRect": case "wedgeRoundRectCallout": {
      const r = min * 0.16667;
      const box = `M${n1(x + r)} ${n1(y)}H${n1(x + w - r)}q${n1(r)} 0 ${n1(r)} ${n1(r)}V${n1(y + h - r)}q0 ${n1(r)} ${n1(-r)} ${n1(r)}`;
      const tail = s.kind === "roundRect" ? "" : `H${n1(x + w * 0.4167)}L${n1(x + w * 0.2917)} ${n1(y + h * 1.125)}L${n1(x + w * 0.1667)} ${n1(y + h)}`;
      return `${box}${tail}H${n1(x + r)}q${n1(-r)} 0 ${n1(-r)} ${n1(-r)}V${n1(y + r)}q0 ${n1(-r)} ${n1(r)} ${n1(-r)}Z`;
    }
    default: return poly([0, 0], [w, 0], [w, h], [0, h]);
  }
}

/** Where text sits in each shape, as fractions of its box: left, top, right, bottom. */
const TEXT_BOX: Partial<Record<ShapeKind, [number, number, number, number]>> = {
  ellipse: [0.146, 0.146, 0.854, 0.854], triangle: [0.25, 0.5, 0.75, 1], diamond: [0.25, 0.25, 0.75, 0.75], hexagon: [0.14, 0.1, 0.86, 0.9],
  rightArrow: [0, 0.25, 0.85, 0.75], leftArrow: [0.15, 0.25, 1, 0.75], upArrow: [0.25, 0.15, 0.75, 1], downArrow: [0.25, 0, 0.75, 0.85], star5: [0.31, 0.38, 0.69, 0.76],
};

function wrapText(text: string, size: number, max: number): string[] {
  const out: string[] = [];
  for (const para of text.split("\n")) {
    let line = "";
    for (const word of para.split(/\s+/)) {
      const next = line ? `${line} ${word}` : word;
      if (line && textWidth(next, size) > max) { out.push(line); line = word; } else line = next;
    }
    out.push(line);
  }
  return out;
}

export function shapeSvg(s: ShapeData, W: number, H: number): string {
  const lw = s.line ? (s.lineWidth * 96) / 72 : 0;
  const stroke = s.line ? ` stroke="${s.line}" stroke-width="${n1(lw)}"` : "";
  const body: string[] = [];
  // Half of the outline falls outside the shape, so leave room for it.
  const pad = lw / 2;
  if (isLine(s.kind)) {
    const head = s.kind === "arrow" ? 3 * Math.max(lw, 1.5) : 0;
    const flat = H <= 24;
    const y1 = flat ? H / 2 : s.flip ? H - pad : pad, y2 = flat ? H / 2 : s.flip ? pad : H - pad;
    const x1 = pad, x2 = W - pad;
    const len = Math.hypot(x2 - x1, y2 - y1) || 1;
    const ux = (x2 - x1) / len, uy = (y2 - y1) / len;
    body.push(`<path d="M${n1(x1)} ${n1(y1)}L${n1(x2 - ux * head)} ${n1(y2 - uy * head)}" fill="none"${stroke}/>`);
    if (head) body.push(`<path d="M${n1(x2)} ${n1(y2)}L${n1(x2 - ux * head - uy * head * 0.5)} ${n1(y2 - uy * head + ux * head * 0.5)}L${n1(x2 - ux * head + uy * head * 0.5)} ${n1(y2 - uy * head - ux * head * 0.5)}Z" fill="${s.line ?? "#000000"}"/>`);
  } else {
    const w = Math.max(1, W - lw), full = Math.max(1, H - lw);
    // The tail of a speech bubble hangs below its box.
    const h = s.kind === "wedgeRoundRectCallout" ? full / 1.125 : full;
    body.push(`<path d="${outline(s, pad, pad, w, h)}" fill="${s.fill ?? "none"}"${stroke} stroke-linejoin="round"/>`);
    if (s.text) {
      const [l, t, r, b] = TEXT_BOX[s.kind] ?? [0, 0, 1, 1];
      const size = (s.textSize * 96) / 72, lh = size * 1.22;
      const left = pad + l * w + 7, right = pad + r * w - 7;
      const lines = wrapText(s.text, size, right - left);
      const y0 = s.textAlign === "left" ? pad + t * h + 5 + size * 0.95 : pad + ((t + b) / 2) * h - (lines.length * lh) / 2 + size * 0.95;
      lines.forEach((line, i) => body.push(`<text x="${n1(s.textAlign === "left" ? left : (left + right) / 2)}" y="${n1(y0 + i * lh)}" font-size="${n1(size)}" text-anchor="${s.textAlign === "left" ? "start" : "middle"}" fill="${s.textColor}">${esc(line)}</text>`));
    }
  }
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}" font-family="Calibri, 'Segoe UI', Roboto, Arial, sans-serif">${body.join("")}</svg>`;
}
