// The AI Assistant pane, thesaurus and grammar check.
import { marked } from "marked";
import { S } from "../state";
import { h, icon, openDialog, popupMenu, toast } from "../ui/dom";
import { providerById } from "../../shared/providers";

const SYSTEM = `You are the writing assistant built into a word processor.
Write in British English unless the user's text clearly uses American English.
Return only the finished text the user asked for, formatted as Markdown (headings, bold, italics, lists and tables are fine).
Do not add a preamble, explanation, or closing remark, and do not wrap the answer in a code block.
Keep any {{Field}} mail-merge placeholders and [bracketed] placeholders exactly as they are.`;

interface Target {
  from: number;
  to: number;
  text: string;
  whole: boolean;
}

function target(): Target {
  const { from, to, empty } = S.editor.state.selection;
  if (!empty) return { from, to, text: S.editor.state.doc.textBetween(from, to, "\n\n", "\n"), whole: false };
  const size = S.editor.state.doc.content.size;
  return { from: 0, to: size, text: S.editor.getText({ blockSeparator: "\n\n" }), whole: true };
}

export const AI_ACTIONS: { id: string; label: string; icon: string; instruction: string; needsText: boolean }[] = [
  { id: "improve", label: "Improve writing", icon: "Wand2", instruction: "Improve the clarity, flow and word choice of this text while keeping its meaning and length roughly the same.", needsText: true },
  { id: "grammar", label: "Fix spelling & grammar", icon: "SpellCheck", instruction: "Correct the spelling, grammar and punctuation of this text. Change nothing else.", needsText: true },
  { id: "shorter", label: "Make shorter", icon: "Shrink", instruction: "Rewrite this text to be about half as long, keeping the key points.", needsText: true },
  { id: "longer", label: "Make longer", icon: "Expand", instruction: "Expand this text with more detail and explanation, about twice as long, in the same style.", needsText: true },
  { id: "formal", label: "More formal", icon: "FileSignature", instruction: "Rewrite this text in a more formal, professional tone.", needsText: true },
  { id: "friendly", label: "More friendly", icon: "Feather", instruction: "Rewrite this text in a warmer, friendlier tone.", needsText: true },
  { id: "simplify", label: "Simplify (plain English)", icon: "BookOpen", instruction: "Rewrite this text in plain English that a 12-year-old could understand.", needsText: true },
  { id: "summarise", label: "Summarise", icon: "ScrollText", instruction: "Summarise this text as a short paragraph followed by 3–5 key bullet points.", needsText: true },
  { id: "bullets-letter", label: "Bullet points → letter", icon: "Mail", instruction: "Turn these notes or bullet points into a well-structured, polite letter in UK format, with a greeting, clear paragraphs and a sign-off. Use [placeholders] for any missing names or addresses.", needsText: true },
  { id: "continue", label: "Continue writing", icon: "PenLine", instruction: "Continue writing from where this text ends, in the same style, for one or two paragraphs. Return only the new text.", needsText: true },
];

const TONES = ["Professional", "Confident", "Friendly", "Persuasive", "Empathetic", "Concise", "Academic", "Casual"];
const LANGUAGES = ["French", "German", "Spanish", "Italian", "Portuguese", "Dutch", "Polish", "Welsh", "Irish", "Chinese (Simplified)", "Japanese", "Arabic", "Hindi", "Urdu"];

let panel: HTMLElement;
let output: HTMLElement;
let outputActions: HTMLElement;
let status: HTMLElement;
let input: HTMLTextAreaElement;
let currentId: string | null = null;
let buffer = "";
let lastTarget: Target | null = null;
let lastInsertMode: "replace" | "insert" = "replace";

export function buildAiPanel(): HTMLElement {
  input = h("textarea", { class: "ai-input", rows: 3, placeholder: "Ask AI to write or change something…\ne.g. “Draft a letter to my landlord about a leaking roof”" });
  input.addEventListener("keydown", (e) => {
    if (e.key === "Enter" && (e.ctrlKey || e.metaKey)) {
      e.preventDefault();
      runPrompt();
    }
  });
  output = h("div", { class: "ai-output doc-content" });
  status = h("div", { class: "ai-status" });
  outputActions = h(
    "div",
    { class: "ai-out-actions hidden" },
    h("button", { class: "btn primary", onclick: () => applyResult("replace") }, icon("Replace", 14), " Replace"),
    h("button", { class: "btn", onclick: () => applyResult("insert") }, icon("Plus", 14), " Insert"),
    h("button", { class: "btn", onclick: () => { navigator.clipboard.writeText(buffer); toast("Copied"); } }, icon("Copy", 14)),
    h("button", { class: "btn", title: "Discard", onclick: () => clearOutput() }, icon("Trash2", 14)),
  );

  const toneSel = h("select", { class: "input", onchange: (e: Event) => { const v = (e.target as HTMLSelectElement).value; (e.target as HTMLSelectElement).value = ""; if (v) runAction(`Rewrite this text in a ${v.toLowerCase()} tone.`, true); } },
    h("option", { value: "" }, "Change tone…"), ...TONES.map((t) => h("option", { value: t }, t)));
  const langSel = h("select", { class: "input", onchange: (e: Event) => { const v = (e.target as HTMLSelectElement).value; (e.target as HTMLSelectElement).value = ""; if (v) runAction(`Translate this text into ${v}. Keep the formatting.`, true); } },
    h("option", { value: "" }, "Translate to…"), ...LANGUAGES.map((t) => h("option", { value: t }, t)));

  panel = h(
    "aside",
    { class: "side-pane", id: "ai-pane" },
    h("div", { class: "pane-head" }, icon("Sparkles", 16), h("span", {}, "AI Assistant"), h("span", { class: "flex" }),
      h("button", { class: "icon-btn", title: "AI settings", onclick: () => import("../dialogs").then((m) => m.showOptions("ai")) }, icon("Settings", 15)),
      h("button", { class: "icon-btn", title: "Close", onclick: () => toggleAiPane(false) }, icon("X", 15))),
    h("div", { class: "pane-body" },
      h("div", { class: "ai-provider", id: "ai-provider" }),
      h("div", { class: "ai-hint muted" }, "Actions use your selection, or the whole document if nothing is selected."),
      h("div", { class: "ai-actions" }, ...AI_ACTIONS.map((a) => h("button", { class: "chip", onclick: () => runAction(a.instruction, a.needsText) }, icon(a.icon, 14), a.label))),
      h("div", { class: "ai-selects" }, toneSel, langSel),
      h("button", { class: "chip wide", onclick: () => grammarCheck() }, icon("SpellCheck", 14), "Check grammar & style (explain issues)"),
      h("div", { class: "ai-prompt" }, input,
        h("div", { class: "ai-prompt-row" },
          h("span", { class: "muted small" }, "Ctrl+Enter to send"),
          h("button", { class: "btn", id: "ai-stop", onclick: () => stop(), style: "display:none" }, icon("Square", 13), " Stop"),
          h("button", { class: "btn primary", onclick: () => runPrompt() }, icon("Sparkles", 14), " Generate"))),
      status,
      output,
      outputActions,
    ),
  );

  window.api.onAiEvent((e) => {
    if (e.id !== currentId) return;
    if (e.type === "text") {
      buffer += e.text;
      renderOutput();
    } else if (e.type === "done") {
      finish();
      status.textContent = buffer ? "" : "No text came back. Try rephrasing.";
    } else if (e.type === "error") {
      finish();
      status.innerHTML = "";
      status.append(h("div", { class: "ai-error" }, icon("Info", 14), " ", e.message));
    }
  });
  return panel;
}

export function updateProviderBadge() {
  const el = document.getElementById("ai-provider");
  if (!el) return;
  const ai = S.settings.ai;
  const p = providerById(ai.provider);
  const model = ai.models[p.id] || p.defaultModel;
  const label = p.suggested.find((m) => m.id === model)?.label ?? model;
  const missing = p.needsKey && !ai.keys[p.id] ? " — add an API key" : !model ? " — choose a model" : "";
  el.textContent = `${p.label.replace(/ \(.*\)$/, "")}: ${label || "no model"}${missing}`;
  el.title = "Click to change the AI provider or model";
  el.onclick = () => import("../dialogs").then((m) => m.showOptions("ai"));
}

export function toggleAiPane(show?: boolean) {
  const on = show ?? !document.body.classList.contains("show-ai");
  document.body.classList.toggle("show-ai", on);
  if (on) {
    updateProviderBadge();
    setTimeout(() => input.focus(), 50);
  }
  S.refresh();
}

function renderOutput() {
  output.innerHTML = marked.parse(buffer, { async: false }) as string;
  output.scrollTop = output.scrollHeight;
}

function clearOutput() {
  buffer = "";
  output.innerHTML = "";
  outputActions.classList.add("hidden");
  status.textContent = "";
}

function start(prompt: string, t: Target | null, mode: "replace" | "insert", system = SYSTEM) {
  stop();
  clearOutput();
  toggleAiPane(true);
  lastTarget = t;
  lastInsertMode = mode;
  currentId = crypto.randomUUID();
  status.innerHTML = "";
  status.append(h("span", { class: "spinner" }), " Writing…");
  (document.getElementById("ai-stop") as HTMLElement).style.display = "";
  window.api.aiStart({ id: currentId, system, prompt });
}

function finish() {
  (document.getElementById("ai-stop") as HTMLElement).style.display = "none";
  if (buffer) outputActions.classList.remove("hidden");
  currentId = null;
}

function stop() {
  if (currentId) window.api.aiCancel(currentId);
  finish();
}

export function runAction(instruction: string, needsText: boolean) {
  const t = target();
  if (needsText && !t.text.trim()) {
    toast("Type or select some text first.");
    return;
  }
  const isContinue = /^Continue writing/.test(instruction);
  start(`${instruction}\n\n<text>\n${t.text}\n</text>`, isContinue ? { ...t, from: t.to, to: t.to } : t, isContinue ? "insert" : "replace");
}

function runPrompt() {
  const q = input.value.trim();
  if (!q) return;
  const t = target();
  const sel = !t.whole ? `\n\nSelected text:\n<text>\n${t.text}\n</text>` : t.text.trim() ? `\n\nCurrent document (for context):\n<document>\n${t.text.slice(0, 60000)}\n</document>` : "";
  // A free-form request replaces the selection when there is one, otherwise it inserts at the cursor.
  const pos = S.editor.state.selection.from;
  start(`${q}${sel}`, t.whole ? { from: pos, to: pos, text: "", whole: false } : t, t.whole ? "insert" : "replace");
}

export function aiDraft(request: string) {
  const pos = S.editor.state.selection.from;
  start(request, { from: pos, to: pos, text: "", whole: false }, "insert");
}

function applyResult(mode: "replace" | "insert") {
  if (!buffer) return;
  const html = marked.parse(buffer, { async: false }) as string;
  const t = lastTarget ?? target();
  const ed = S.editor;
  if (mode === "replace" && lastInsertMode === "replace") {
    ed.chain().focus().insertContentAt({ from: Math.max(0, t.from), to: Math.min(t.to, ed.state.doc.content.size) }, html).run();
  } else {
    const pos = lastInsertMode === "insert" ? t.from : ed.state.selection.to;
    ed.chain().focus().insertContentAt(Math.min(pos, ed.state.doc.content.size), html).run();
  }
  clearOutput();
}

// ---------- thesaurus ----------

export async function thesaurus(anchor?: HTMLElement) {
  const { state } = S.editor;
  let { from, to } = state.selection;
  if (from === to) {
    // Expand to the word around the cursor.
    const $pos = state.doc.resolve(from);
    const text = $pos.parent.textContent;
    const off = $pos.parentOffset;
    let a = off;
    let b = off;
    while (a > 0 && /[\p{L}'’-]/u.test(text[a - 1])) a--;
    while (b < text.length && /[\p{L}'’-]/u.test(text[b])) b++;
    from = $pos.start() + a;
    to = $pos.start() + b;
  }
  const word = state.doc.textBetween(from, to).trim();
  if (!word || word.split(/\s+/).length > 3) {
    toast("Put the cursor on a word to look up.");
    return;
  }
  const sentence = state.doc.resolve(from).parent.textContent.slice(0, 400);
  const list = h("div", { class: "thes-list" }, h("span", { class: "spinner" }), " Looking up synonyms…");
  const d = openDialog(`Thesaurus — “${word}”`, list, undefined, { width: 380 });
  void anchor;
  const id = crypto.randomUUID();
  let text = "";
  const off = window.api.onAiEvent((e) => {
    if (e.id !== id) return;
    if (e.type === "text") text += e.text;
    if (e.type === "error") {
      list.textContent = e.message;
      off();
    }
    if (e.type === "done") {
      off();
      const words = text.split(/[\n,]+/).map((w) => w.replace(/^[-*•\d.\s]+/, "").trim()).filter((w) => w && w.length < 40).slice(0, 16);
      list.innerHTML = "";
      if (!words.length) list.textContent = "No synonyms found.";
      for (const w of words) {
        list.append(h("button", { class: "chip", onclick: () => { S.editor.chain().focus().insertContentAt({ from, to }, w).run(); d.close(); } }, w));
      }
    }
  });
  window.api.aiStart({
    id,
    system: "You are a thesaurus. Reply with synonyms only, one per line, best first, matching the word's sense and form in the sentence. British English. No numbering, no commentary.",
    prompt: `Word: ${word}\nSentence: ${sentence}\nGive up to 12 synonyms.`,
  });
  d.result.then(() => {
    off();
    window.api.aiCancel(id);
  });
}

// ---------- grammar check ----------

interface Issue {
  original: string;
  suggestion: string;
  reason: string;
}

export async function grammarCheck() {
  const t = target();
  if (!t.text.trim()) {
    toast("There's no text to check.");
    return;
  }
  const body = h("div", { class: "grammar-list" }, h("span", { class: "spinner" }), " Checking your writing…");
  const d = openDialog("Editor — grammar & style", body, undefined, { width: 560 });
  const id = crypto.randomUUID();
  let text = "";
  const off = window.api.onAiEvent((e) => {
    if (e.id !== id) return;
    if (e.type === "text") text += e.text;
    if (e.type === "error") {
      body.textContent = e.message;
      off();
    }
    if (e.type === "done") {
      off();
      let issues: Issue[] = [];
      try {
        const json = text.slice(text.indexOf("["), text.lastIndexOf("]") + 1);
        issues = JSON.parse(json);
      } catch {
        body.textContent = "The checker's reply couldn't be read. Try again.";
        return;
      }
      body.innerHTML = "";
      if (!issues.length) {
        body.append(h("p", {}, "No issues found. Nice writing!"));
        return;
      }
      body.append(h("p", { class: "muted" }, `${issues.length} suggestion${issues.length === 1 ? "" : "s"} (UK English).`));
      for (const is of issues) {
        const row = h("div", { class: "issue" },
          h("div", {}, h("del", {}, is.original), " → ", h("ins", {}, is.suggestion)),
          h("div", { class: "muted small" }, is.reason));
        const accept = h("button", { class: "btn", onclick: () => {
          if (applyFix(is.original, is.suggestion)) { row.classList.add("done"); accept.remove(); }
          else toast("Couldn't find that text any more.");
        } }, "Accept");
        row.append(accept);
        body.append(row);
      }
    }
  });
  window.api.aiStart({
    id,
    system:
      "You are a careful UK English proofreader. Find spelling, grammar, punctuation, word-choice and clarity issues. " +
      'Reply with only a JSON array: [{"original": "exact text from the document (a few words, enough to be unique)", "suggestion": "replacement text", "reason": "short reason"}]. ' +
      "Use [] if there are no issues. Never invent text that isn't in the document.",
    prompt: `<text>\n${t.text.slice(0, 60000)}\n</text>`,
  });
  d.result.then(() => {
    off();
    window.api.aiCancel(id);
  });
}

function applyFix(original: string, suggestion: string): boolean {
  let found: { from: number; to: number } | null = null;
  S.editor.state.doc.descendants((node, pos) => {
    if (found || !node.isTextblock) return !found;
    const idx = node.textContent.indexOf(original);
    if (idx >= 0) {
      // Map the text offset back to a document position (no inline atoms assumed in between).
      let offset = 0;
      node.forEach((child, childOffset) => {
        if (found) return;
        const len = child.isText ? child.text!.length : 1;
        if (idx >= offset && idx < offset + len) {
          const start = pos + 1 + childOffset + (idx - offset);
          found = { from: start, to: start + original.length };
        }
        offset += len;
      });
    }
    return false;
  });
  if (!found) return false;
  S.editor.chain().focus().insertContentAt(found, suggestion).run();
  return true;
}

export function aiQuickMenu(anchor: HTMLElement) {
  popupMenu(anchor, [
    ...AI_ACTIONS.map((a) => ({ label: a.label, icon: a.icon, run: () => runAction(a.instruction, a.needsText) })),
    "sep",
    { label: "Thesaurus", icon: "BookA", run: () => thesaurus() },
    { label: "Check grammar & style", icon: "SpellCheck", run: () => grammarCheck() },
  ]);
}
