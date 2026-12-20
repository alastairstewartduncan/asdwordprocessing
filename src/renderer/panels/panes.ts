// Navigation pane (search + headings), Comments pane and the Replace dialog.
import { S, authorName } from "../state";
import { collectComments } from "../doc/model";
import { searchKey } from "../editor/search";
import { h, icon, openDialog, prompt, toast } from "../ui/dom";

// ---------- Navigation ----------

let navSearch: HTMLInputElement;
let navCount: HTMLElement;
let navHeadings: HTMLElement;

export function buildNavPane(): HTMLElement {
  navSearch = h("input", { class: "input", placeholder: "Search document", type: "search" });
  navCount = h("div", { class: "muted small nav-count" });
  navHeadings = h("div", { class: "nav-headings" });
  navSearch.addEventListener("input", () => {
    S.editor.commands.setSearch(navSearch.value);
    updateNavCount();
  });
  navSearch.addEventListener("keydown", (e) => {
    if (e.key === "Enter") {
      e.preventDefault();
      if (e.shiftKey) S.editor.commands.findPrev();
      else S.editor.commands.findNext();
      updateNavCount();
    } else if (e.key === "Escape") {
      toggleNavPane(false);
      S.editor.commands.focus();
    }
  });
  return h(
    "aside",
    { class: "side-pane left", id: "nav-pane" },
    h("div", { class: "pane-head" }, icon("ListTree", 16), h("span", {}, "Navigation"), h("span", { class: "flex" }),
      h("button", { class: "icon-btn", title: "Close", onclick: () => toggleNavPane(false) }, icon("X", 15))),
    h("div", { class: "pane-body" },
      h("div", { class: "nav-search" }, navSearch,
        h("button", { class: "icon-btn", title: "Previous result", onclick: () => { S.editor.commands.findPrev(); updateNavCount(); } }, icon("ChevronUp", 15)),
        h("button", { class: "icon-btn", title: "Next result", onclick: () => { S.editor.commands.findNext(); updateNavCount(); } }, icon("ChevronDown", 15))),
      navCount,
      h("div", { class: "pane-sub" }, "Headings"),
      navHeadings,
    ),
  );
}

function updateNavCount() {
  const s = searchKey.getState(S.editor.state);
  if (!s?.term) navCount.textContent = "";
  else navCount.textContent = s.results.length ? `Result ${s.index + 1} of ${s.results.length}` : "No results";
}

export function toggleNavPane(show?: boolean, focusSearch = false) {
  const on = show ?? !document.body.classList.contains("show-nav");
  document.body.classList.toggle("show-nav", on);
  if (on) {
    refreshNav();
    if (focusSearch) {
      const sel = S.editor.state.selection;
      if (!sel.empty) navSearch.value = S.editor.state.doc.textBetween(sel.from, sel.to).slice(0, 100);
      setTimeout(() => { navSearch.focus(); navSearch.select(); navSearch.dispatchEvent(new Event("input")); }, 30);
    }
  } else {
    S.editor.commands.clearSearch();
  }
  S.refresh();
}

export function refreshNav() {
  if (!document.body.classList.contains("show-nav")) return;
  navHeadings.innerHTML = "";
  const items: { level: number; text: string; pos: number }[] = [];
  S.editor.state.doc.descendants((n, pos) => {
    if (n.type.name === "heading" && n.textContent.trim()) items.push({ level: n.attrs.level, text: n.textContent, pos });
  });
  if (!items.length) navHeadings.append(h("p", { class: "muted small" }, "Use heading styles (Home ▸ Styles) to build an outline here."));
  for (const it of items) {
    navHeadings.append(
      h("button", { class: `nav-h nav-l${it.level}`, onclick: () => {
        S.editor.chain().focus().setTextSelection(it.pos + 1).run();
        const dom = S.editor.view.nodeDOM(it.pos) as HTMLElement | null;
        dom?.scrollIntoView({ block: "start", behavior: "smooth" });
      } }, it.text),
    );
  }
  updateNavCount();
}

// ---------- Replace ----------

export function showReplaceDialog() {
  const sel = S.editor.state.selection;
  const findIn = h("input", { class: "input", value: sel.empty ? searchKey.getState(S.editor.state)?.term ?? "" : S.editor.state.doc.textBetween(sel.from, sel.to).slice(0, 100) });
  const replIn = h("input", { class: "input" });
  const matchCase = h("input", { type: "checkbox" });
  const whole = h("input", { type: "checkbox" });
  const info = h("div", { class: "muted small" });
  const run = () => {
    const ok = S.editor.commands.setSearch(findIn.value, { matchCase: matchCase.checked, wholeWord: whole.checked });
    const s = searchKey.getState(S.editor.state)!;
    info.textContent = findIn.value ? (ok ? `${s.results.length} match${s.results.length === 1 ? "" : "es"}` : "No matches") : "";
  };
  findIn.addEventListener("input", run);
  matchCase.addEventListener("change", run);
  whole.addEventListener("change", run);
  const d = openDialog(
    "Find and Replace",
    [
      h("label", { class: "field" }, h("span", {}, "Find what"), findIn),
      h("label", { class: "field" }, h("span", {}, "Replace with"), replIn),
      h("div", { class: "row gap" }, h("label", { class: "check" }, matchCase, " Match case"), h("label", { class: "check" }, whole, " Whole words only")),
      info,
    ],
    [
      { label: "Find Next", value: "next" },
      { label: "Replace", value: "replace" },
      { label: "Replace All", value: "all" },
      { label: "Close", value: "close", primary: true },
    ],
    {
      width: 460,
      onButton: (v) => {
        if (v === "close" || v === "cancel") return true;
        if (!findIn.value) return false;
        if (searchKey.getState(S.editor.state)?.term !== findIn.value) run();
        if (v === "next") S.editor.commands.findNext();
        if (v === "replace") S.editor.commands.replaceCurrent(replIn.value);
        if (v === "all") {
          const n = searchKey.getState(S.editor.state)!.results.length;
          S.editor.commands.replaceAll(replIn.value);
          toast(`Replaced ${n} occurrence${n === 1 ? "" : "s"}.`);
        }
        run();
        return false;
      },
    },
  );
  run();
  d.result.then(() => {
    if (!document.body.classList.contains("show-nav")) S.editor.commands.clearSearch();
    S.editor.commands.focus();
  });
}

// ---------- Comments ----------

let commentsList: HTMLElement;

export function buildCommentsPane(): HTMLElement {
  commentsList = h("div", { class: "comments-list" });
  return h(
    "aside",
    { class: "side-pane", id: "comments-pane" },
    h("div", { class: "pane-head" }, icon("MessageSquare", 16), h("span", {}, "Comments"), h("span", { class: "flex" }),
      h("button", { class: "icon-btn", title: "New comment", onclick: () => newComment() }, icon("MessageSquarePlus", 15)),
      h("button", { class: "icon-btn", title: "Close", onclick: () => toggleCommentsPane(false) }, icon("X", 15))),
    h("div", { class: "pane-body" }, commentsList),
  );
}

export function toggleCommentsPane(show?: boolean) {
  const on = show ?? !document.body.classList.contains("show-comments");
  document.body.classList.toggle("show-comments", on);
  refreshComments();
  S.refresh();
}

export async function newComment() {
  const { empty } = S.editor.state.selection;
  if (empty) {
    toast("Select the text you want to comment on.");
    return;
  }
  const text = await prompt("New Comment", `Comment (as ${authorName()})`);
  if (!text?.trim()) return;
  S.editor.chain().focus().addComment({ id: crypto.randomUUID(), author: authorName(), text: text.trim() }).run();
  toggleCommentsPane(true);
}

export function deleteCommentAtCursor() {
  const marks = S.editor.state.selection.$from.marks();
  const m = marks.find((x) => x.type.name === "comment");
  if (!m) {
    toast("Put the cursor inside a comment to delete it.");
    return;
  }
  S.editor.commands.removeComment(m.attrs.id);
}

export function refreshComments() {
  if (!commentsList || !document.body.classList.contains("show-comments")) return;
  const comments = collectComments(S.editor.getJSON());
  commentsList.innerHTML = "";
  if (!comments.length) commentsList.append(h("p", { class: "muted small" }, "No comments. Select text and choose Review ▸ New Comment."));
  for (const c of comments) {
    commentsList.append(
      h("div", { class: "comment-card" },
        h("div", { class: "comment-head" }, h("span", { class: "avatar" }, (c.author || "A")[0].toUpperCase()), h("strong", {}, c.author || "Author"),
          h("span", { class: "muted small" }, c.date ? new Date(c.date).toLocaleString("en-GB", { dateStyle: "short", timeStyle: "short" }) : "")),
        h("div", { class: "comment-text", onclick: () => goToComment(c.id) }, c.text),
        h("div", { class: "comment-actions" },
          h("button", { class: "link-btn", onclick: async () => { const t = await prompt("Edit Comment", "Comment", c.text); if (t !== null) S.editor.commands.updateComment(c.id, t); } }, "Edit"),
          h("button", { class: "link-btn", onclick: () => S.editor.commands.removeComment(c.id) }, "Resolve"))),
    );
  }
}

function goToComment(id: string) {
  let pos = -1;
  S.editor.state.doc.descendants((n, p) => {
    if (pos >= 0) return false;
    if (n.marks.some((m) => m.type.name === "comment" && m.attrs.id === id)) pos = p;
  });
  if (pos >= 0) {
    S.editor.chain().focus().setTextSelection(pos).scrollIntoView().run();
  }
}
