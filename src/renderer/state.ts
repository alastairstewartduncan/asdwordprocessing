// Shared application state for the renderer.
import type { Editor } from "@tiptap/core";
import type { AppSettings, SaveFormat } from "../shared/types";
import type { DocSettings } from "./doc/model";
import type { MergeData } from "./features/text-tools";

export interface CurrentFile {
  path: string | null;
  name: string;
  format: SaveFormat;
  /** Parts of the original file this app can't keep; the first save asks before replacing it. */
  lost?: string[];
}

export const S = {
  editor: null as unknown as Editor,
  settings: null as unknown as AppSettings,
  doc: null as unknown as DocSettings,
  file: { path: null, name: "Document1", format: "docx" } as CurrentFile,
  dirty: false,
  zoom: 1,
  focusMode: false,
  showFormatting: false,
  merge: null as MergeData | null,
  mergePreview: -1,
  untitledCounter: 1,
  /** Called whenever anything that the UI reflects changes. */
  refresh: () => {},
};

export function docKey() {
  return S.file.path ?? `untitled:${S.file.name}`;
}

export function authorName() {
  return S.settings.authorName || "Author";
}
