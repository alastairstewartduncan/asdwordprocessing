// Equations. They're typed and kept as LaTeX, drawn by the browser as MathML, and saved to
// Word as real Word equations (OMML). Pure apart from DOMParser.
import temml from "temml";
import { escapeXml as esc } from "../io/style-utils";

export function latexToMathml(latex: string, display = false): string {
  return temml.renderToString(latex, { displayMode: display, throwOnError: false, trust: false, annotate: true, maxExpand: 500 });
}

/** What's wrong with an equation, or null when it's fine. */
export function latexError(latex: string): string | null {
  try {
    temml.renderToString(latex, { throwOnError: true, trust: false, maxExpand: 500 });
    return null;
  } catch (e) {
    return e instanceof Error ? e.message.split("\n")[0].replace(/^ParseError:\s*/, "") : String(e);
  }
}

const NARY = "∑∏∐∫∬∭∮∯∰⋃⋂⋁⋀⨁⨂⨀⨆";
const els = (e: Element | null | undefined): Element[] => {
  const out: Element[] = [];
  for (let n = e?.firstChild ?? null; n; n = n.nextSibling) if (n.nodeType === 1) out.push(n as Element);
  return out;
};
const name = (e: Element) => e.nodeName.replace(/^.*:/, "");

// ---------- MathML to Word ----------

const val = (tag: string, v: string) => `<m:${tag} m:val="${esc(v)}"/>`;
const run = (t: string, plain = false) => (t ? `<m:r>${plain ? "<m:rPr><m:sty m:val=\"p\"/></m:rPr>" : ""}<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr><m:t xml:space="preserve">${esc(t)}</m:t></m:r>` : "");
const arg = (tag: string, inner: string) => `<m:${tag}>${inner}</m:${tag}>`;
const isNary = (e: Element): boolean => (name(e) === "mo" ? (e.textContent ?? "").length > 0 && NARY.includes((e.textContent ?? "").trim()) : name(e) === "mrow" && els(e).length === 1 && isNary(els(e)[0]));
const nary = (op: Element, sub: string, sup: string, body: string, stacked: boolean) =>
  `<m:nary><m:naryPr>${val("chr", (op.textContent ?? "").trim())}${val("limLoc", stacked ? "undOvr" : "subSup")}${sub ? "" : val("subHide", "1")}${sup ? "" : val("supHide", "1")}</m:naryPr>${arg("sub", sub)}${arg("sup", sup)}${arg("e", body)}</m:nary>`;

/** Turns a row of MathML into Word's elements. A sum or integral takes the term after it. */
function row(list: Element[]): string {
  const first = list[0], last = list[list.length - 1];
  const fence = (e: Element | undefined, form: string) => !!e && name(e) === "mo" && e.getAttribute("fence") === "true" && e.getAttribute("form") === form;
  if (list.length > 1 && fence(first, "prefix") && fence(last, "postfix"))
    return `<m:d><m:dPr>${val("begChr", (first.textContent ?? "").trim())}${val("endChr", (last.textContent ?? "").trim())}</m:dPr>${arg("e", row(list.slice(1, -1)))}</m:d>`;
  // Plain groups are opened up, so a sum inside one still finds the term after it.
  const open = (e: Element): Element[] => {
    const k = els(e);
    return name(e) === "mrow" && !(k.length > 1 && fence(k[0], "prefix")) ? k.flatMap(open) : [e];
  };
  list = list.flatMap(open);
  let out = "";
  for (let i = 0; i < list.length; i++) {
    const e = list[i], k = els(e), n = name(e);
    const scripted = /^(msub|msup|msubsup|munder|mover|munderover)$/.test(n) && isNary(k[0]);
    if (scripted || (n === "mo" && isNary(e))) {
      let j = i + 1;
      while (j < list.length && !(name(list[j]) === "mo" && /^[+\-−=<>≤≥≈≠,;±]$/.test((list[j].textContent ?? "").trim()))) j++;
      const body = row(list.slice(i + 1, j));
      const sub = /^(msub|munder)/.test(n) ? node(k[1]) : "";
      const sup = /^(msup|mover)$/.test(n) ? node(k[1]) : /^(msubsup|munderover)$/.test(n) ? node(k[2]) : "";
      out += nary(scripted ? k[0] : e, sub, sup, body, /^m(under|over|underover)$/.test(n));
      i = j - 1;
    } else out += node(e);
  }
  return out;
}

function node(e: Element | undefined): string {
  if (!e) return "";
  const k = els(e);
  const t = e.textContent ?? "";
  switch (name(e)) {
    case "math": case "mrow": case "mstyle": case "mpadded": case "mtd": return row(k);
    case "semantics": return node(k[0]);
    case "annotation": case "mphantom": return "";
    case "mi": return run(t, t.length > 1 || e.getAttribute("mathvariant") === "normal");
    case "mn": return run(t);
    case "mo": return run(t.replace(/[\u2061-\u2064]/g, ""));
    case "mtext": case "ms": return run(t.replace(/\u00a0/g, " "), true);
    case "mspace": return parseFloat(e.getAttribute("width") ?? "0") >= 0.9 ? run("\u2003") : "";
    case "mfrac": return `<m:f>${/^0/.test(e.getAttribute("linethickness") ?? "") ? `<m:fPr>${val("type", "noBar")}</m:fPr>` : ""}${arg("num", node(k[0]))}${arg("den", node(k[1]))}</m:f>`;
    case "msqrt": return `<m:rad><m:radPr>${val("degHide", "1")}</m:radPr><m:deg/>${arg("e", row(k))}</m:rad>`;
    case "mroot": return `<m:rad>${arg("deg", node(k[1]))}${arg("e", node(k[0]))}</m:rad>`;
    case "msup": return `<m:sSup>${arg("e", node(k[0]))}${arg("sup", node(k[1]))}</m:sSup>`;
    case "msub": return `<m:sSub>${arg("e", node(k[0]))}${arg("sub", node(k[1]))}</m:sSub>`;
    case "msubsup": return `<m:sSubSup>${arg("e", node(k[0]))}${arg("sub", node(k[1]))}${arg("sup", node(k[2]))}</m:sSubSup>`;
    case "munder": {
      const u = (k[1]?.textContent ?? "").trim();
      if (u === "⏟") return `<m:groupChr><m:groupChrPr>${val("chr", "⏟")}</m:groupChrPr>${arg("e", node(k[0]))}</m:groupChr>`;
      return `<m:limLow>${arg("e", node(k[0]))}${arg("lim", node(k[1]))}</m:limLow>`;
    }
    case "mover": {
      const o = (k[1]?.textContent ?? "").trim();
      if (/^[‾¯_―]$/.test(o)) return `<m:bar><m:barPr>${val("pos", "top")}</m:barPr>${arg("e", node(k[0]))}</m:bar>`;
      if (o === "⏞") return `<m:groupChr><m:groupChrPr>${val("chr", "⏞")}${val("pos", "top")}${val("vertJc", "bot")}</m:groupChrPr>${arg("e", node(k[0]))}</m:groupChr>`;
      const acc = ({ "^": "\u0302", ˆ: "\u0302", "~": "\u0303", "˜": "\u0303", "˙": "\u0307", "¨": "\u0308", "→": "\u20d7", "⃗": "\u20d7", "ˇ": "\u030c" } as Record<string, string>)[o];
      if (acc) return `<m:acc><m:accPr>${val("chr", acc)}</m:accPr>${arg("e", node(k[0]))}</m:acc>`;
      return `<m:limUpp>${arg("e", node(k[0]))}${arg("lim", node(k[1]))}</m:limUpp>`;
    }
    case "munderover": return `<m:limUpp>${arg("e", `<m:limLow>${arg("e", node(k[0]))}${arg("lim", node(k[1]))}</m:limLow>`)}${arg("lim", node(k[2]))}</m:limUpp>`;
    case "mtable": return `<m:m>${k.map((r) => arg("mr", els(r).map((c) => arg("e", row(els(c)))).join(""))).join("")}</m:m>`;
    default: return k.length ? row(k) : run(t);
  }
}

/** The inside of a Word <m:oMath> for an equation. */
export function latexToOmml(latex: string, display = false): string {
  const doc = new DOMParser().parseFromString(latexToMathml(latex, display).replace(/&nbsp;/g, "\u00a0"), "text/xml");
  return node(doc.documentElement);
}

// ---------- Word to LaTeX ----------

const SYMBOLS: Record<string, string> = {
  α: "alpha", β: "beta", γ: "gamma", δ: "delta", ε: "varepsilon", ϵ: "epsilon", ζ: "zeta", η: "eta", θ: "theta", ϑ: "vartheta", ι: "iota", κ: "kappa", λ: "lambda",
  μ: "mu", ν: "nu", ξ: "xi", π: "pi", ρ: "rho", σ: "sigma", ς: "varsigma", τ: "tau", υ: "upsilon", φ: "varphi", ϕ: "phi", χ: "chi", ψ: "psi", ω: "omega",
  Γ: "Gamma", Δ: "Delta", Θ: "Theta", Λ: "Lambda", Ξ: "Xi", Π: "Pi", Σ: "Sigma", Φ: "Phi", Ψ: "Psi", Ω: "Omega",
  "×": "times", "÷": "div", "±": "pm", "∓": "mp", "⋅": "cdot", "≤": "le", "≥": "ge", "≠": "ne", "≈": "approx", "≡": "equiv", "∼": "sim", "∝": "propto", "∞": "infty",
  "∂": "partial", "∇": "nabla", "∈": "in", "∉": "notin", "⊂": "subset", "⊆": "subseteq", "∪": "cup", "∩": "cap", "∅": "emptyset", "∀": "forall", "∃": "exists",
  "→": "to", "←": "leftarrow", "⇒": "Rightarrow", "⇔": "Leftrightarrow", "↔": "leftrightarrow", "∧": "wedge", "∨": "vee", "¬": "neg", "…": "ldots", "⋯": "cdots", "ℏ": "hbar", "∴": "therefore",
  "∑": "sum", "∏": "prod", "∐": "coprod", "∫": "int", "∬": "iint", "∭": "iiint", "∮": "oint", "⋃": "bigcup", "⋂": "bigcap", "⋁": "bigvee", "⋀": "bigwedge", "⨁": "bigoplus", "⨂": "bigotimes",
};
const FUNCS = /^(sin|cos|tan|sec|csc|cot|arcsin|arccos|arctan|sinh|cosh|tanh|coth|log|ln|lg|exp|lim|max|min|sup|inf|det|dim|ker|gcd|deg|arg|hom|limsup|liminf|Pr)$/;

const escapeTex = (s: string) => s.replace(/[\\{}#$%&_^~]/g, (c) => (c === "\\" ? "\\backslash " : c === "^" ? "\\hat{}" : c === "~" ? "\\sim " : `\\${c}`));
/** Letters Word stores in its maths alphabets (𝑥) back as plain ones. */
const plainLetters = (s: string) => s.replace(/ℎ/g, "h").replace(/[\u{1D400}-\u{1D7FF}]/gu, (c) => c.normalize("NFKC"));
const tex = (s: string) => [...plainLetters(s)].map((c) => (SYMBOLS[c] ? `\\${SYMBOLS[c]} ` : c === "−" ? "-" : c === "\u2003" ? "\\quad " : /[\u200b\u2061-\u2064]/.test(c) ? "" : escapeTex(c))).join("");
const kid = (e: Element | undefined, n: string) => els(e).find((k) => name(k) === n);
const prop = (e: Element, p: string) => { const k = kid(kid(e, `${name(e)}Pr`), p); return k ? k.getAttribute("m:val") ?? "" : undefined; };
const on = (v: string | undefined) => v !== undefined && !/^(0|off|false)$/.test(v);
const DELIM: Record<string, string> = { "{": "\\{", "}": "\\}", "": ".", "⟨": "\\langle ", "⟩": "\\rangle ", "‖": "\\|", "⌊": "\\lfloor ", "⌋": "\\rfloor ", "⌈": "\\lceil ", "⌉": "\\rceil " };
/** A base for a script: single symbols don't need braces. */
const base = (s: string) => (/^(\\[a-zA-Z]+ ?|[^\\{}])$/.test(s) ? s : `{${s}}`);

function wtex(e: Element | undefined): string {
  if (!e) return "";
  const inner = (n: string) => wtex(kid(e, n));
  switch (name(e)) {
    case "r": {
      const t = els(e).filter((k) => name(k) === "t").map((k) => k.textContent ?? "").join("");
      const pr = kid(e, "rPr");
      const sty = kid(pr, "sty")?.getAttribute("m:val");
      if (on(kid(pr, "nor") ? kid(pr, "nor")!.getAttribute("m:val") ?? "1" : undefined)) return `\\text{${escapeTex(t)}}`;
      if (sty === "p" && /[A-Za-z]/.test(t)) {
        const f = t.trim();
        return FUNCS.test(f) ? `\\${f} ` : /^[A-Za-z]+$/.test(t) ? `\\mathrm{${t}}` : `\\text{${escapeTex(t)}}`;
      }
      return tex(t);
    }
    case "f": { const type = prop(e, "type"); return type === "noBar" ? `{${inner("num")} \\atop ${inner("den")}}` : type === "lin" ? `${base(inner("num"))}/${base(inner("den"))}` : `\\frac{${inner("num")}}{${inner("den")}}`; }
    case "sSup": return `${base(inner("e"))}^{${inner("sup")}}`;
    case "sSub": return `${base(inner("e"))}_{${inner("sub")}}`;
    case "sSubSup": return `${base(inner("e"))}_{${inner("sub")}}^{${inner("sup")}}`;
    case "sPre": return `{}_{${inner("sub")}}^{${inner("sup")}}${inner("e")}`;
    case "rad": { const deg = inner("deg"); return deg && !on(prop(e, "degHide")) ? `\\sqrt[${deg}]{${inner("e")}}` : `\\sqrt{${inner("e")}}`; }
    case "d": {
      const beg = prop(e, "begChr") ?? "(", end = prop(e, "endChr") ?? ")", sep = prop(e, "sepChr") ?? "|";
      const parts = els(e).filter((k) => name(k) === "e").map(wtex);
      const only = els(kid(e, "e"));
      // A bracketed matrix is written with its own environment.
      if (parts.length === 1 && only.length === 1 && name(only[0]) === "m") {
        const env = ({ "()": "pmatrix", "[]": "bmatrix", "{}": "Bmatrix", "||": "vmatrix", "‖‖": "Vmatrix" } as Record<string, string>)[beg + end];
        if (env) return parts[0].replace("{matrix}", `{${env}}`).replace(/\{matrix\}$/, `{${env}}`);
      }
      if (parts.length === 1 && only.length === 1 && name(only[0]) === "eqArr" && beg === "{" && !end) return parts[0].replace("{aligned}", "{cases}").replace(/\{aligned\}$/, "{cases}");
      return `\\left${DELIM[beg] ?? beg}${parts.join(`\\middle${DELIM[sep] ?? sep}`)}\\right${DELIM[end] ?? end}`;
    }
    case "nary": {
      const chr = prop(e, "chr") ?? "∫";
      const sub = on(prop(e, "subHide")) ? "" : inner("sub"), sup = on(prop(e, "supHide")) ? "" : inner("sup");
      return `${SYMBOLS[chr] ? `\\${SYMBOLS[chr]}` : chr}${sub ? `_{${sub}}` : ""}${sup ? `^{${sup}}` : ""} ${inner("e")}`;
    }
    case "func": return `${inner("fName")} ${inner("e")}`;
    case "limLow": { const b = inner("e"); return /^\\[a-z]+ ?$/.test(b) ? `${b.trim()}_{${inner("lim")}}` : `\\underset{${inner("lim")}}{${b}}`; }
    case "limUpp": return `\\overset{${inner("lim")}}{${inner("e")}}`;
    case "acc": {
      const cmd = ({ "\u0302": "hat", "\u0303": "tilde", "\u0307": "dot", "\u0308": "ddot", "\u20d7": "vec", "\u030c": "check", "\u0304": "bar", "\u0305": "overline" } as Record<string, string>)[prop(e, "chr") ?? "\u0302"] ?? "hat";
      return `\\${cmd}{${inner("e")}}`;
    }
    case "bar": return `\\${prop(e, "pos") === "top" ? "overline" : "underline"}{${inner("e")}}`;
    case "groupChr": return `\\${prop(e, "pos") === "top" ? "overbrace" : "underbrace"}{${inner("e")}}`;
    case "borderBox": return `\\boxed{${inner("e")}}`;
    case "m": return `\\begin{matrix}${els(e).filter((k) => name(k) === "mr").map((r) => els(r).map(wtex).join(" & ")).join(" \\\\ ")}\\end{matrix}`;
    case "eqArr": return `\\begin{aligned}${els(e).filter((k) => name(k) === "e").map((x) => wtex(x).replace(/\\&/g, "&")).join(" \\\\ ")}\\end{aligned}`;
    default:
      if (/Pr$/.test(name(e))) return "";
      return els(e).map(wtex).join("");
  }
}

export const ommlToLatex = (oMath: Element): string => wtex(oMath).replace(/\s+/g, " ").trim();

// ---------- plain text ----------

/** An equation as readable text, for formats that can't hold one. */
export function latexToText(latex: string): string {
  const flat = (e: Element | undefined): string => {
    if (!e) return "";
    const k = els(e);
    const p = (x: Element) => { const s = flat(x); return s.length > 1 && !/^[\d.]+$/.test(s) && !/^\w+$/.test(s) ? `(${s})` : s; };
    switch (name(e)) {
      case "semantics": return flat(k[0]);
      case "annotation": return "";
      case "mfrac": return `${p(k[0])}/${p(k[1])}`;
      case "msqrt": return `√(${k.map(flat).join("")})`;
      case "mroot": return `${flat(k[1])}√(${flat(k[0])})`;
      case "msup": case "mover": return `${p(k[0])}^${p(k[1])}`;
      case "msub": case "munder": return `${p(k[0])}_${p(k[1])}`;
      case "msubsup": case "munderover": return `${p(k[0])}_${p(k[1])}^${p(k[2])}`;
      case "mtable": return k.map((r) => els(r).map(flat).join(", ")).join("; ");
      case "mspace": return " ";
      default: return k.length ? k.map(flat).join("") : (e.textContent ?? "").replace(/[\u2061-\u2064]/g, "").replace(/^([=+−<>≤≥≈≠±×]|→)$/, " $1 ");
    }
  };
  const doc = new DOMParser().parseFromString(latexToMathml(latex), "text/xml");
  return flat(doc.documentElement).replace(/ {2,}/g, " ").trim();
}
