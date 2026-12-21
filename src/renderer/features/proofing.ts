// A writing check that runs on this computer: no account, no internet, nothing sent anywhere.

export interface Finding {
  /** Index of the paragraph, and the characters within it. */
  block: number;
  from: number;
  to: number;
  text: string;
  /** Replacement text, if there's one obvious fix. */
  fix?: string;
  reason: string;
  kind: "Correctness" | "Clarity" | "UK spelling";
}

const PHRASES: [RegExp, string, string][] = [
  [/\b(could|should|would|must|might) of\b/gi, "$1 have", "“Of” should be “have”."],
  [/\balot\b/gi, "a lot", "“A lot” is two words."],
  [/\byour welcome\b/gi, "you're welcome", "Short for “you are”."],
  [/\b(more|less|better|worse|rather|other|bigger|smaller|higher|lower|faster|greater) then\b/gi, "$1 than", "Use “than” to compare."],
  [/\bi\b(?=\s|')(?!\.)/g, "I", "“I” is always a capital."],
  [/\bin order to\b/gi, "to", "Shorter."],
  [/\bdue to the fact that\b/gi, "because", "Shorter."],
  [/\bat this (?:point|moment) in time\b/gi, "now", "Shorter."],
  [/\bin the event that\b/gi, "if", "Shorter."],
  [/\ba (?:large|great) number of\b/gi, "many", "Shorter."],
  [/\bin spite of the fact that\b/gi, "although", "Shorter."],
  [/\bprior to\b/gi, "before", "Plainer."],
  [/\bwith regards? to\b/gi, "about", "Plainer."],
  [/\butilis(e|es|ed|ing)\b/gi, "us$1", "Plainer."],
];
const CLARITY = /Shorter|Plainer/;

const UK: Record<string, string> = {
  color: "colour", colors: "colours", colored: "coloured", favorite: "favourite", favorites: "favourites", favor: "favour", behavior: "behaviour",
  honor: "honour", labor: "labour", neighbor: "neighbour", neighbors: "neighbours", harbor: "harbour", center: "centre", centers: "centres",
  theater: "theatre", liter: "litre", liters: "litres", fiber: "fibre", organize: "organise", organized: "organised", organizing: "organising",
  organization: "organisation", organizations: "organisations", realize: "realise", realized: "realised", recognize: "recognise", recognized: "recognised",
  apologize: "apologise", analyze: "analyse", analyzed: "analysed", summarize: "summarise", customize: "customise", prioritize: "prioritise",
  traveling: "travelling", traveled: "travelled", canceled: "cancelled", canceling: "cancelling", modeling: "modelling", jewelry: "jewellery",
  gray: "grey", catalog: "catalogue", aluminum: "aluminium", defense: "defence", offense: "offence", enrollment: "enrolment", fulfill: "fulfil", skeptical: "sceptical",
};

/** Words said twice on purpose. */
const DOUBLES = new Set(["had", "that", "bye", "very", "no", "ha", "so", "night"]);
// "a hour" / "an unique": decided by sound, for the common exceptions.
const AN_WORDS = /^(hour|honest|honour|heir|mba|mp|fbi|nhs|hr|sms|x-ray)/i;
const A_WORDS = /^(uni([^nm]|$)|use|usu|euro|one\b|once|ubiq|ufo|uk\b|us\b|usa|usb|url)/i;

const keepCase = (from: string, to: string) => (/^[A-Z]/.test(from) ? to[0].toUpperCase() + to.slice(1) : to);

export const LONG_SENTENCE = 35;

export function checkWriting(blocks: string[], opts: { uk: boolean }): Finding[] {
  const out: Finding[] = [];
  blocks.forEach((t, block) => {
    const add = (from: number, text: string, reason: string, kind: Finding["kind"], fix?: string) => {
      if (fix !== text) out.push({ block, from, to: from + text.length, text, fix, reason, kind });
    };
    for (const m of t.matchAll(/\b([\p{L}']+)(\s+)\1\b/giu)) if (!DOUBLES.has(m[1].toLowerCase())) add(m.index, m[0], "The word is repeated.", "Correctness", m[1]);
    for (const m of t.matchAll(/(?<=\S) {2,}(?=\S)/g)) add(m.index, m[0], "Extra space.", "Correctness", " ");
    for (const m of t.matchAll(/(?<=[\p{L}\d]) +([,;:.!?])(?=\s|$)/gu)) add(m.index, m[0], "No space before punctuation.", "Correctness", m[1]);
    for (const m of t.matchAll(/(?<=\p{Ll}{2}[.!?] )(\p{Ll})(\p{L}*)/gu)) {
      if (/\b(e\.g|i\.e|etc|vs|approx|no|st|mr|mrs|dr)\.? $/i.test(t.slice(Math.max(0, m.index - 8), m.index))) continue;
      add(m.index, m[0], "A sentence starts with a capital.", "Correctness", m[1].toUpperCase() + m[2]);
    }
    for (const m of t.matchAll(/\b(a|an) ([\p{L}-]+)/giu)) {
      const w = m[2];
      if (/^[A-Z]{2,}/.test(w)) continue; // initials are read letter by letter, so it depends
      if (/^(is|and|or|in|as|are|if|of|at|on|it|i|a|to|also)$/i.test(w)) continue; // the letter A, not the article
      if (m[1] === "A" && !/(^|[.!?“"'(]\s*)$/.test(t.slice(0, m.index))) continue; // "Vitamin A", "Plan A"
      const vowel = AN_WORDS.test(w) || (/^[aeiou]/i.test(w) && !A_WORDS.test(w));
      const right = vowel ? "an" : "a";
      if (m[1].toLowerCase() !== right) add(m.index, m[0], `Use “${right}” before this sound.`, "Correctness", `${keepCase(m[1], right)} ${w}`);
    }
    for (const [re, to, reason] of PHRASES)
      for (const m of t.matchAll(re)) add(m.index, m[0], reason, CLARITY.test(reason) ? "Clarity" : "Correctness", keepCase(m[0], to.includes("$") ? m[0].replace(new RegExp(re.source, "i"), to) : to));
    if (opts.uk)
      for (const m of t.matchAll(/\b[A-Za-z]+\b/g)) {
        const uk = Object.hasOwn(UK, m[0].toLowerCase()) ? UK[m[0].toLowerCase()] : undefined;
        if (uk) add(m.index, m[0], "UK spelling.", "UK spelling", keepCase(m[0], uk));
      }
    for (const m of t.matchAll(/[^.!?]+[.!?]*/g)) {
      const n = (m[0].match(/[\p{L}\p{N}][\p{L}\p{N}'’-]*/gu) ?? []).length;
      if (n > LONG_SENTENCE) add(m.index + (m[0].length - m[0].trimStart().length), m[0].trim(), `A long sentence (${n} words). Try splitting it.`, "Clarity");
    }
  });
  return out.sort((a, b) => a.block - b.block || a.from - b.from);
}

export interface DocShape {
  headings: { level: number; text: string }[];
  imagesWithoutAlt: number;
  tablesWithoutHeader: number;
  vagueLinks: string[];
}

/** Things that make a document hard to use with a screen reader. */
export function checkAccessibility(d: DocShape): string[] {
  const out: string[] = [];
  if (d.imagesWithoutAlt) out.push(`${d.imagesWithoutAlt} picture${d.imagesWithoutAlt > 1 ? "s have" : " has"} no description. Click the picture, then Insert ▸ Alt Text.`);
  if (d.tablesWithoutHeader) out.push(`${d.tablesWithoutHeader} table${d.tablesWithoutHeader > 1 ? "s have" : " has"} no header row. Click in the table, then Table ▸ Header Row.`);
  d.headings.forEach((h, i) => {
    const prev = d.headings[i - 1];
    if (prev && h.level > prev.level + 1) out.push(`“${h.text}” jumps from Heading ${prev.level} to Heading ${h.level}.`);
  });
  for (const l of d.vagueLinks) out.push(`The link “${l}” doesn't say where it goes.`);
  return out;
}
