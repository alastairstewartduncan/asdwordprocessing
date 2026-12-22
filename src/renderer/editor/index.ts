import { Editor } from "@tiptap/core";
import StarterKit from "@tiptap/starter-kit";
import { TextStyleKit } from "@tiptap/extension-text-style";
import { TableKit } from "@tiptap/extension-table";
import Image from "@tiptap/extension-image";
import TextAlign from "@tiptap/extension-text-align";
import Highlight from "@tiptap/extension-highlight";
import Subscript from "@tiptap/extension-subscript";
import Superscript from "@tiptap/extension-superscript";
import { CharacterCount, Placeholder } from "@tiptap/extensions";
import { Comment, Deletion, Insertion, PageBreak, TableOfContents, TrackChanges } from "./extensions";
import { Caps, Footnote, ParagraphFormatting } from "./format";
import { ChartNode, Equation, ShapeNode } from "./objects";
import { Search } from "./search";

export interface EditorOptions {
  element: HTMLElement;
  getAuthor: () => string;
  onUpdate: () => void;
  onSelectionUpdate: () => void;
}

export function createEditor(opts: EditorOptions): Editor {
  return new Editor({
    element: opts.element,
    extensions: [
      StarterKit.configure({
        heading: { levels: [1, 2, 3, 4, 5, 6] },
        link: { openOnClick: false, autolink: true, defaultProtocol: "https" },
      }),
      TextStyleKit,
      TableKit.configure({ table: { resizable: true } }),
      Image.configure({
        allowBase64: true,
        inline: false,
        resize: { enabled: true, alwaysPreserveAspectRatio: true, minWidth: 40, minHeight: 40 },
      }),
      TextAlign.configure({ types: ["heading", "paragraph"] }),
      Highlight.configure({ multicolor: true }),
      Subscript,
      Superscript,
      CharacterCount,
      Placeholder.configure({ placeholder: "Start typing…" }),
      PageBreak,
      TableOfContents,
      Comment,
      Insertion,
      Deletion,
      TrackChanges.configure({ getAuthor: opts.getAuthor }),
      ParagraphFormatting,
      Caps,
      Footnote,
      Equation,
      ChartNode,
      ShapeNode,
      Search,
    ],
    content: "<p></p>",
    autofocus: true,
    editorProps: {
      attributes: { class: "doc-content", spellcheck: "true" },
    },
    onUpdate: opts.onUpdate,
    onSelectionUpdate: opts.onSelectionUpdate,
    onTransaction: opts.onSelectionUpdate,
  });
}
