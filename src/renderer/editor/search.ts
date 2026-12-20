// Find & replace with highlighted matches.
import { Extension } from "@tiptap/core";
import { Plugin, PluginKey, TextSelection } from "@tiptap/pm/state";
import { Decoration, DecorationSet } from "@tiptap/pm/view";
import type { Node as PMNode } from "@tiptap/pm/model";

export interface SearchState {
  term: string;
  matchCase: boolean;
  wholeWord: boolean;
  results: { from: number; to: number }[];
  index: number;
}

export const searchKey = new PluginKey<SearchState>("search");

declare module "@tiptap/core" {
  interface Commands<ReturnType> {
    search: {
      setSearch: (term: string, opts?: { matchCase?: boolean; wholeWord?: boolean }) => ReturnType;
      findNext: () => ReturnType;
      findPrev: () => ReturnType;
      replaceCurrent: (text: string) => ReturnType;
      replaceAll: (text: string) => ReturnType;
      clearSearch: () => ReturnType;
    };
  }
}

function escapeRe(s: string) {
  return s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function find(doc: PMNode, term: string, matchCase: boolean, wholeWord: boolean) {
  const results: { from: number; to: number }[] = [];
  if (!term) return results;
  const re = new RegExp(wholeWord ? `\\b${escapeRe(term)}\\b` : escapeRe(term), matchCase ? "g" : "gi");
  doc.descendants((node, pos) => {
    if (!node.isTextblock) return;
    // Build the block's text with a position map so matches can span marks.
    let text = "";
    const positions: number[] = [];
    node.forEach((child, offset) => {
      if (child.isText) {
        for (let i = 0; i < child.text!.length; i++) {
          text += child.text![i];
          positions.push(pos + 1 + offset + i);
        }
      } else {
        text += "\uFFFC";
        positions.push(pos + 1 + offset);
      }
    });
    let m: RegExpExecArray | null;
    while ((m = re.exec(text))) {
      if (!m[0].length) {
        re.lastIndex++;
        continue;
      }
      results.push({ from: positions[m.index], to: positions[m.index + m[0].length - 1] + 1 });
    }
    return false;
  });
  return results;
}

export const Search = Extension.create({
  name: "search",
  addCommands() {
    const update =
      (patch: Partial<SearchState>, select = false) =>
      ({ tr, state, dispatch }: { tr: import("@tiptap/pm/state").Transaction; state: import("@tiptap/pm/state").EditorState; dispatch?: (tr: import("@tiptap/pm/state").Transaction) => void }) => {
        const cur = searchKey.getState(state)!;
        const next = { ...cur, ...patch };
        next.results = find(tr.doc, next.term, next.matchCase, next.wholeWord);
        if (next.index >= next.results.length) next.index = 0;
        tr.setMeta(searchKey, next);
        const r = next.results[next.index];
        if (select && r) tr.setSelection(TextSelection.create(tr.doc, r.from, r.to)).scrollIntoView();
        dispatch?.(tr);
        return next.results.length > 0;
      };
    return {
      setSearch: (term, opts) => (props) =>
        update({ term, matchCase: !!opts?.matchCase, wholeWord: !!opts?.wholeWord, index: 0 }, true)(props),
      findNext: () => (props) => {
        const s = searchKey.getState(props.state)!;
        if (!s.results.length) return false;
        return update({ index: (s.index + 1) % s.results.length }, true)(props);
      },
      findPrev: () => (props) => {
        const s = searchKey.getState(props.state)!;
        if (!s.results.length) return false;
        return update({ index: (s.index - 1 + s.results.length) % s.results.length }, true)(props);
      },
      replaceCurrent: (text) => (props) => {
        const s = searchKey.getState(props.state)!;
        const r = s.results[s.index];
        if (!r) return false;
        if (text) props.tr.insertText(text, r.from, r.to);
        else props.tr.delete(r.from, r.to);
        return update({}, true)(props);
      },
      replaceAll: (text) => (props) => {
        const s = searchKey.getState(props.state)!;
        if (!s.results.length) return false;
        for (const r of [...s.results].reverse()) {
          if (text) props.tr.insertText(text, r.from, r.to);
          else props.tr.delete(r.from, r.to);
        }
        return update({ index: 0 })(props) || true;
      },
      clearSearch: () => (props) => update({ term: "", index: 0 })(props) || true,
    };
  },
  addProseMirrorPlugins() {
    return [
      new Plugin<SearchState>({
        key: searchKey,
        state: {
          init: () => ({ term: "", matchCase: false, wholeWord: false, results: [], index: 0 }),
          apply(tr, value) {
            const meta = tr.getMeta(searchKey) as SearchState | undefined;
            if (meta) return meta;
            if (tr.docChanged && value.term) {
              return { ...value, results: find(tr.doc, value.term, value.matchCase, value.wholeWord) };
            }
            return value;
          },
        },
        props: {
          decorations(state) {
            const s = searchKey.getState(state);
            if (!s?.results.length) return null;
            return DecorationSet.create(
              state.doc,
              s.results.map((r, i) => Decoration.inline(r.from, r.to, { class: i === s.index ? "search-hit current" : "search-hit" })),
            );
          },
        },
      }),
    ];
  },
});
