// Reads charts and shapes out of a Word file's drawing XML.
import { CHART_COLORS, SHAPES, defaultShape, type ChartData, type ChartKind, type ShapeData, type ShapeKind } from "../doc/graphics";

const kids = (e: Element | null | undefined): Element[] => {
  const out: Element[] = [];
  for (let n = e?.firstChild ?? null; n; n = n.nextSibling) if (n.nodeType === 1) out.push(n as Element);
  return out;
};
const kid = (e: Element | null | undefined, name: string) => kids(e).find((k) => k.nodeName === name);
const all = (e: Element | Document | null | undefined, name: string): Element[] => (e ? Array.from(e.getElementsByTagName(name)) : []);
const attr = (e: Element | null | undefined, n = "val") => (e?.hasAttribute(n) ? e.getAttribute(n)! : undefined);

/** Lightens or darkens a colour the way Office does for its theme colours. */
function adjust(hex: string, e: Element): string {
  let [r, g, b] = [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16));
  const pct = (n: string) => { const v = attr(kid(e, n)); return v === undefined ? undefined : +v / 100000; };
  const mod = pct("a:lumMod"), off = pct("a:lumOff"), tint = pct("a:tint"), shade = pct("a:shade");
  const each = (f: (c: number) => number) => { [r, g, b] = [r, g, b].map(f); };
  if (mod !== undefined) each((c) => c * mod);
  if (off !== undefined) each((c) => c + 255 * off);
  if (shade !== undefined) each((c) => c * shade);
  if (tint !== undefined) each((c) => 255 - (255 - c) * tint);
  return `#${[r, g, b].map((c) => Math.round(Math.min(255, Math.max(0, c))).toString(16).padStart(2, "0")).join("")}`;
}

/** The colour inside a fill or line: undefined when it isn't said, null for none. */
export function drawingColor(e: Element | undefined, theme: Record<string, string>): string | null | undefined {
  if (!e) return undefined;
  if (kid(e, "a:noFill")) return null;
  const c = kids(kid(e, "a:solidFill") ?? (kid(e, "a:srgbClr") || kid(e, "a:schemeClr") ? e : undefined))[0];
  if (!c) return undefined;
  const hex = c.nodeName === "a:srgbClr" ? `#${attr(c)}` : c.nodeName === "a:sysClr" ? `#${attr(c, "lastClr")}` : theme[({ tx1: "dk1", bg1: "lt1", tx2: "dk2", bg2: "lt2" } as Record<string, string>)[attr(c) ?? ""] ?? attr(c) ?? ""];
  return hex && /^#[0-9a-f]{6}$/i.test(hex) ? adjust(hex.toLowerCase(), c) : undefined;
}

const KINDS: Record<string, ChartKind> = {
  "c:barChart": "column", "c:bar3DChart": "column", "c:lineChart": "line", "c:line3DChart": "line", "c:areaChart": "area", "c:area3DChart": "area",
  "c:pieChart": "pie", "c:pie3DChart": "pie", "c:ofPieChart": "pie", "c:doughnutChart": "doughnut",
};

/** Reads a chart part. Returns null for kinds that can't be shown (scatter, stock…). */
export function readChart(doc: Document, theme: Record<string, string>): { data: ChartData; exact: boolean } | null {
  const area = all(doc, "c:plotArea")[0];
  const plots = kids(area).filter((k) => /Chart$/.test(k.nodeName));
  const plot = plots.find((p) => KINDS[p.nodeName]);
  if (!plot) return null;
  let kind = KINDS[plot.nodeName];
  if (kind === "column" && attr(kid(plot, "c:barDir")) === "bar") kind = "bar";
  const grouping = attr(kid(plot, "c:grouping")) ?? "";
  const cache = (e: Element | undefined): string[] => {
    const pts = all(e, "c:pt");
    const n = Number(attr(all(e, "c:ptCount")[0]) ?? pts.length);
    const out: string[] = Array(Math.min(500, Math.max(0, n || 0))).fill("");
    for (const p of pts) { const i = Number(attr(p, "idx")); if (i < out.length) out[i] = all(p, "c:v").map((v) => v.textContent ?? "").join(" "); }
    return out;
  };
  let labels: string[] = [];
  const series = plots.filter((p) => KINDS[p.nodeName]).flatMap((p) => kids(p).filter((k) => k.nodeName === "c:ser")).map((s, i) => {
    const cat = cache(kid(s, "c:cat"));
    if (cat.length > labels.length) labels = cat;
    const sp = kid(s, "c:spPr");
    const color = (kind === "line" ? drawingColor(kid(sp, "a:ln"), theme) : undefined) ?? drawingColor(sp, theme) ?? theme[`accent${(i % 6) + 1}`] ?? CHART_COLORS[i % CHART_COLORS.length];
    return { name: cache(kid(s, "c:tx"))[0] ?? all(kid(s, "c:tx"), "c:v")[0]?.textContent ?? `Series ${i + 1}`, values: cache(kid(s, "c:val")).map((v) => Number(v) || 0), color };
  });
  if (!series.length) return null;
  const longest = Math.max(labels.length, ...series.map((s) => s.values.length));
  labels = Array.from({ length: longest }, (_x, i) => labels[i] || String(i + 1));
  const round = kind === "pie" || kind === "doughnut";
  const chart = all(doc, "c:chart")[0];
  let title = all(kid(chart, "c:title"), "a:t").map((t) => t.textContent ?? "").join("");
  // Word names a one-series chart after its series unless told not to.
  if (!title && kid(chart, "c:title") && series.length === 1) title = series[0].name;
  return {
    data: { kind, title, labels, series: series.map((s) => ({ name: s.name, values: labels.map((_l, i) => s.values[i] ?? 0), ...(round ? {} : { color: s.color }) })), ...(/tacked/.test(grouping) && kind !== "line" ? { stacked: true } : {}) },
    exact: plots.length === 1 && !/3D|ofPie/.test(plot.nodeName) && grouping !== "percentStacked",
  };
}

/** Reads one drawn shape. Returns null when it isn't one of the app's own kinds. */
export function readShape(wsp: Element, theme: Record<string, string>, lines: string[]): { data: ShapeData; exact: boolean; callout: boolean } | null {
  const sp = kid(wsp, "wps:spPr");
  const prst = attr(kid(sp, "a:prstGeom"), "prst") ?? "";
  const ln = kid(sp, "a:ln");
  const head = ["a:headEnd", "a:tailEnd"].some((n) => { const t = attr(kid(ln, n), "type"); return !!t && t !== "none"; });
  const kind: ShapeKind | undefined = prst === "line" || prst === "straightConnector1" ? (head ? "arrow" : "line") : SHAPES.find((s) => s.id === prst)?.id;
  if (!kind) return null;
  const d = defaultShape(kind);
  // Colours not set on the shape itself come from its style.
  const style = kid(wsp, "wps:style");
  const fill = drawingColor(sp, theme), line = drawingColor(ln, theme);
  const styled = (n: string) => (attr(kid(style, n), "idx") === "0" ? null : drawingColor(kid(style, n), theme) ?? null);
  const xfrm = kid(sp, "a:xfrm");
  const run = all(wsp, "w:r").find((r) => all(r, "w:t").length);
  const rPr = kid(run, "w:rPr");
  const color = attr(kid(rPr, "w:color"), "w:val");
  const size = Number(attr(kid(rPr, "w:sz"), "w:val"));
  const para = all(wsp, "w:p")[0];
  const jc = attr(kid(kid(para, "w:pPr"), "w:jc"), "w:val");
  const text = lines.join("\n").trim();
  const looks = new Set(all(wsp, "w:r").filter((r) => all(r, "w:t").length).map((r) => kids(kid(r, "w:rPr")).map((k) => `${k.nodeName}${attr(k, "w:val") ?? ""}`).filter((k) => !/^w:(lang|rFonts|noProof)/.test(k)).join()));
  const rot = Number(attr(xfrm, "rot") ?? 0);
  return {
    data: {
      ...d,
      fill: d.fill === null ? null : fill !== undefined ? fill : styled("a:fillRef") ?? null,
      line: line !== undefined ? line : styled("a:lnRef"),
      lineWidth: Math.round((Number(attr(ln, "w") ?? 12700) / 12700) * 100) / 100 || 1,
      text,
      textColor: color && /^[0-9a-f]{6}$/i.test(color) ? `#${color.toLowerCase()}` : styled("a:fontRef") ?? "#000000",
      textSize: size ? size / 2 : 11,
      textAlign: jc === "center" ? "center" : "left",
      ...(attr(xfrm, "flipV") === "1" ? { flip: true } : {}),
    },
    exact: !rot && attr(xfrm, "flipH") !== "1" && looks.size <= 1 && !kids(sp).some((k) => /^a:(gradFill|blipFill|pattFill|effectLst|scene3d)$/.test(k.nodeName) && k.firstChild) && !kids(kid(kid(sp, "a:prstGeom"), "a:avLst")).length,
    callout: kind === "wedgeRoundRectCallout",
  };
}
