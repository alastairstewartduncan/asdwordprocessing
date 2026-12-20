// Word count, readability and mail-merge data parsing.

export function countWords(text: string): number {
  const m = text.match(/[\p{L}\p{N}][\p{L}\p{N}'’-]*/gu);
  return m ? m.length : 0;
}

export function countSentences(text: string): number {
  const m = text.match(/[^.!?]+[.!?]+(\s|$)/g);
  const n = m ? m.length : 0;
  return Math.max(n, text.trim() ? 1 : 0);
}

export function countSyllables(word: string): number {
  let w = word.toLowerCase().replace(/[^a-z]/g, "");
  if (!w) return 0;
  if (w.length <= 3) return 1;
  w = w.replace(/(?:[^laeiouy]es|ed|[^laeiouy]e)$/, "").replace(/^y/, "");
  const groups = w.match(/[aeiouy]{1,2}/g);
  return Math.max(1, groups ? groups.length : 1);
}

export interface Readability {
  words: number;
  sentences: number;
  syllables: number;
  characters: number;
  paragraphs: number;
  readingEase: number;
  gradeLevel: number;
  label: string;
  readingMinutes: number;
}

export function readability(text: string): Readability {
  const wordsList = text.match(/[\p{L}\p{N}][\p{L}\p{N}'’-]*/gu) ?? [];
  const words = wordsList.length;
  const sentences = countSentences(text);
  const syllables = wordsList.reduce((a, w) => a + countSyllables(w), 0);
  const wps = words / Math.max(1, sentences);
  const spw = syllables / Math.max(1, words);
  const ease = words ? 206.835 - 1.015 * wps - 84.6 * spw : 0;
  const grade = words ? 0.39 * wps + 11.8 * spw - 15.59 : 0;
  const label =
    !words ? "—"
    : ease >= 80 ? "Very easy"
    : ease >= 70 ? "Easy"
    : ease >= 60 ? "Plain English"
    : ease >= 50 ? "Fairly difficult"
    : ease >= 30 ? "Difficult"
    : "Very difficult";
  return {
    words,
    sentences,
    syllables,
    characters: text.replace(/\s/g, "").length,
    paragraphs: text.split(/\n+/).filter((p) => p.trim()).length,
    readingEase: Math.round(ease * 10) / 10,
    gradeLevel: Math.max(0, Math.round(grade * 10) / 10),
    label,
    readingMinutes: Math.max(1, Math.round(words / 230)),
  };
}

/** RFC 4180-ish CSV parser (also handles TSV). Returns rows of cells. */
export function parseCsv(text: string, delimiter?: string): string[][] {
  const d = delimiter ?? (text.split("\n")[0].includes("\t") && !text.split("\n")[0].includes(",") ? "\t" : ",");
  const rows: string[][] = [];
  let row: string[] = [];
  let cell = "";
  let quoted = false;
  const s = text.replace(/^\uFEFF/, "");
  for (let i = 0; i < s.length; i++) {
    const c = s[i];
    if (quoted) {
      if (c === '"') {
        if (s[i + 1] === '"') {
          cell += '"';
          i++;
        } else quoted = false;
      } else cell += c;
    } else if (c === '"') quoted = true;
    else if (c === d) {
      row.push(cell);
      cell = "";
    } else if (c === "\n" || c === "\r") {
      if (c === "\r" && s[i + 1] === "\n") i++;
      row.push(cell);
      rows.push(row);
      row = [];
      cell = "";
    } else cell += c;
  }
  if (cell || row.length) {
    row.push(cell);
    rows.push(row);
  }
  return rows.filter((r) => r.some((c) => c.trim()));
}

export interface MergeData {
  fields: string[];
  records: Record<string, string>[];
}

export function rowsToMergeData(rows: unknown[][]): MergeData {
  if (!rows.length) return { fields: [], records: [] };
  const fields = rows[0].map((c, i) => String(c ?? "").trim() || `Column${i + 1}`);
  const records = rows.slice(1).map((r) => {
    const rec: Record<string, string> = {};
    fields.forEach((f, i) => {
      const v = r[i];
      rec[f] = v instanceof Date ? v.toLocaleDateString("en-GB") : v === null || v === undefined ? "" : String(v);
    });
    return rec;
  });
  return { fields, records };
}

/** Replace {{Field}} placeholders (case-insensitive, spaces allowed) in a string. */
export function fillMergeFields(s: string, rec: Record<string, string>): string {
  const lower = new Map(Object.entries(rec).map(([k, v]) => [k.toLowerCase().trim(), v]));
  return s.replace(/\{\{\s*([^}]+?)\s*\}\}/g, (all, name: string) => lower.get(name.toLowerCase()) ?? all);
}
