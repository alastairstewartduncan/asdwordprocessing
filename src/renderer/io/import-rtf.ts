// Reads Rich Text Format (.rtf) files into editor HTML: paragraphs, bold, italic,
// underline, strike-through, sub/superscript, colours, font sizes, alignment, tables
// and pictures (PNG and JPEG).
import type { ImportResult } from "./importers";

interface State { b: boolean; i: boolean; ul: boolean; strike: boolean; sub: boolean; sup: boolean; fs: number; cf: number; f: number; skip: boolean; uc: number }

const DESTINATIONS = new Set([
  "fonttbl", "colortbl", "stylesheet", "info", "header", "footer", "headerl", "headerr", "headerf", "footerl", "footerr", "footerf",
  "footnote", "annotation", "xmlnstbl", "listtable", "listoverridetable", "rsidtbl", "generator", "themedata", "colorschememapping",
  "latentstyles", "datastore", "fldinst", "pgdsctbl", "filetbl", "revtbl", "author", "operator", "title", "subject", "keywords", "comment",
  "doccomm", "nonshppict", "bkmkstart", "bkmkend", "object", "objdata", "pn", "pntext", "pntxta", "pntxtb", "listtext", "mmathPr", "wgrffmtfilter",
]);

function esc(s: string) {
  return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

export function importRtf(rtf: string): ImportResult {
  if (!/^\s*\{\\rtf/.test(rtf)) throw new Error("This doesn't look like a Rich Text (.rtf) file.");
  const colors: string[] = [""];
  const fonts = new Map<number, string>();
  // Colour and font tables.
  const ct = /\{\\colortbl\s*;?([^}]*)\}/.exec(rtf);
  if (ct) {
    for (const entry of ct[1].split(";")) {
      const r = /\\red(\d+)/.exec(entry), g = /\\green(\d+)/.exec(entry), b = /\\blue(\d+)/.exec(entry);
      if (r && g && b) colors.push(`#${[r, g, b].map((m) => (+m[1]).toString(16).padStart(2, "0")).join("")}`);
    }
  }
  const ft = /\{\\fonttbl((?:[^{}]|\{[^{}]*\})*)\}/.exec(rtf);
  if (ft) for (const m of ft[1].matchAll(/\\f(\d+)[^ ;]*\s+([^;{}]+);/g)) fonts.set(+m[1], m[2].trim());

  const out: string[] = []; // finished blocks
  let para = ""; // inline HTML of the current paragraph
  let paraAlign = "left";
  let row: string[] = [];
  let rows: string[][] = [];
  let cell = "";
  let inTable = false; // the current paragraph is in a table (\intbl)
  const stack: State[] = [];
  let st: State = { b: false, i: false, ul: false, strike: false, sub: false, sup: false, fs: 24, cf: 0, f: -1, skip: false, uc: 1 };
  let pendingText = "";
  let skipChars = 0;
  let picture: { hex: string; type: string; depth: number } | null = null;

  const flushText = () => {
    if (!pendingText) return;
    let html = esc(pendingText);
    pendingText = "";
    if (st.b) html = `<strong>${html}</strong>`;
    if (st.i) html = `<em>${html}</em>`;
    if (st.ul) html = `<u>${html}</u>`;
    if (st.strike) html = `<s>${html}</s>`;
    if (st.sub) html = `<sub>${html}</sub>`;
    if (st.sup) html = `<sup>${html}</sup>`;
    const css: string[] = [];
    if (st.cf && colors[st.cf]) css.push(`color:${colors[st.cf]}`);
    if (st.fs && st.fs !== 24) css.push(`font-size:${st.fs / 2}pt`);
    const font = fonts.get(st.f);
    if (font && st.f !== 0) css.push(`font-family:${font}`);
    if (css.length) html = `<span style="${esc(css.join(";"))}">${html}</span>`;
    add(html);
  };
  const add = (html: string) => {
    if (inTable) cell += html;
    else {
      if (rows.length) endTable();
      para += html;
    }
  };
  const endParagraph = () => {
    flushText();
    const align = paraAlign !== "left" ? ` style="text-align:${paraAlign}"` : "";
    if (inTable) cell += "<br>";
    else {
      if (rows.length) endTable();
      out.push(`<p${align}>${para}</p>`);
    }
    para = "";
  };
  const endTable = () => {
    if (rows.length) out.push(`<table><tbody>${rows.map((r) => `<tr>${r.map((c) => `<td><p>${c.replace(/(<br>)+$/, "")}</p></td>`).join("")}</tr>`).join("")}</tbody></table>`);
    rows = [];
  };

  let i = 0;
  const n = rtf.length;
  while (i < n) {
    const ch = rtf[i];
    if (ch === "{") {
      flushText();
      stack.push({ ...st });
      i++;
      // {\* ...} is an optional destination we don't understand.
      if (rtf.startsWith("\\*", i)) {
        st.skip = true;
      }
      continue;
    }
    if (ch === "}") {
      flushText();
      if (picture && stack.length === picture.depth) {
        const hex = picture.hex.replace(/[^0-9a-f]/gi, "");
        if (picture.type !== "unsupported" && hex.length > 16) {
          const bytes = new Uint8Array(hex.length >> 1);
          for (let k = 0; k < bytes.length; k++) bytes[k] = parseInt(hex.substr(k * 2, 2), 16);
          let bin = "";
          for (let k = 0; k < bytes.length; k += 0x8000) bin += String.fromCharCode(...bytes.subarray(k, k + 0x8000));
          add(`<img src="data:image/${picture.type};base64,${btoa(bin)}">`);
        }
        picture = null;
      }
      st = stack.pop() ?? st;
      i++;
      continue;
    }
    if (ch === "\\") {
      const next = rtf[i + 1];
      if (next === "\\" || next === "{" || next === "}") {
        if (!st.skip) pendingText += next;
        i += 2;
        continue;
      }
      if (next === "'") {
        const code = parseInt(rtf.substr(i + 2, 2), 16);
        i += 4;
        if (skipChars > 0) { skipChars--; continue; }
        if (!st.skip && !Number.isNaN(code)) pendingText += new TextDecoder("windows-1252").decode(new Uint8Array([code]));
        continue;
      }
      if (next === "~") { if (!st.skip) pendingText += "\u00a0"; i += 2; continue; }
      if (next === "-" || next === "_") { i += 2; continue; }
      if (next === "\n" || next === "\r") { if (!st.skip) endParagraph(); i += 2; continue; }
      const m = /^\\([a-zA-Z]+)(-?\d+)? ?/.exec(rtf.slice(i, i + 40));
      if (!m) { i++; continue; }
      i += m[0].length;
      const word = m[1];
      const arg = m[2] !== undefined ? parseInt(m[2], 10) : undefined;
      if (DESTINATIONS.has(word)) { st.skip = true; continue; }
      if (word === "pict") { st.skip = true; picture = { hex: "", type: "png", depth: stack.length }; continue; }
      if (picture) {
        if (word === "jpegblip") picture.type = "jpeg";
        else if (word === "pngblip") picture.type = "png";
        else if (word === "wmetafile" || word === "emfblip" || word === "macpict") picture.type = "unsupported";
        continue;
      }
      if (st.skip) continue;
      switch (word) {
        case "par": endParagraph(); break;
        case "line": flushText(); add("<br>"); break;
        case "tab": pendingText += "\t"; break;
        case "page": endParagraph(); out.push('<div data-page-break="true"></div>'); break;
        case "pard": flushText(); paraAlign = "left"; inTable = false; break;
        case "plain": flushText(); st = { ...st, b: false, i: false, ul: false, strike: false, sub: false, sup: false, fs: 24, cf: 0, f: -1 }; break;
        case "qc": paraAlign = "center"; break;
        case "qr": paraAlign = "right"; break;
        case "qj": paraAlign = "justify"; break;
        case "ql": paraAlign = "left"; break;
        case "b": flushText(); st.b = arg !== 0; break;
        case "i": flushText(); st.i = arg !== 0; break;
        case "ul": flushText(); st.ul = arg !== 0; break;
        case "ulnone": flushText(); st.ul = false; break;
        case "strike": flushText(); st.strike = arg !== 0; break;
        case "sub": flushText(); st.sub = true; st.sup = false; break;
        case "super": flushText(); st.sup = true; st.sub = false; break;
        case "nosupersub": flushText(); st.sub = st.sup = false; break;
        case "fs": flushText(); st.fs = arg ?? 24; break;
        case "cf": flushText(); st.cf = arg ?? 0; break;
        case "f": flushText(); st.f = arg ?? -1; break;
        case "uc": st.uc = arg ?? 1; break;
        case "u": {
          let code = arg ?? 0;
          if (code < 0) code += 65536;
          pendingText += String.fromCharCode(code);
          skipChars = st.uc;
          break;
        }
        case "intbl": if (!inTable) { flushText(); inTable = true; if (para) { out.push(`<p>${para}</p>`); para = ""; } } break;
        case "nestcell": case "cell": flushText(); row.push(cell); cell = ""; break;
        case "row": flushText(); rows.push(row); row = []; break;
        case "emdash": pendingText += "—"; break;
        case "endash": pendingText += "–"; break;
        case "bullet": pendingText += "•"; break;
        case "lquote": pendingText += "‘"; break;
        case "rquote": pendingText += "’"; break;
        case "ldblquote": pendingText += "“"; break;
        case "rdblquote": pendingText += "”"; break;
      }
      continue;
    }
    if (ch === "\r" || ch === "\n") { i++; continue; }
    if (picture) { if (stack.length === picture.depth) picture.hex += ch; i++; continue; }
    if (skipChars > 0) { skipChars--; i++; continue; }
    if (!st.skip) pendingText += ch;
    i++;
  }
  flushText();
  if (rows.length) endTable();
  if (para) out.push(`<p>${para}</p>`);
  const html = out.join("");
  return { html: html || "<p></p>", warnings: [] };
}
