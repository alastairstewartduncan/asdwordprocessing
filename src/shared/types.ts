// Types shared by the main process, the preload bridge and the renderer.

export type DocFormat = "docx" | "html" | "md" | "txt";
export type SaveFormat = DocFormat | "odt" | "rtf";
export type ExportFormat = SaveFormat | "pdf";

export interface OpenedFile {
  path: string;
  name: string;
  format: DocFormat;
  /** Base64 for binary formats (docx); UTF-8 text for the rest. */
  data: string;
  encoding: "base64" | "utf8";
}

export interface SaveRequest {
  /** Existing path to overwrite; omitted or null asks with a Save As dialog. */
  path?: string | null;
  suggestedName?: string;
  format: SaveFormat;
  data: string;
  encoding: "base64" | "utf8";
}

export interface SaveResult {
  path: string;
  name: string;
  format: SaveFormat;
}

export interface VersionInfo {
  id: string;
  date: string;
  size: number;
}

export interface PageSetup {
  size: "A4" | "Letter" | "Legal" | "A5";
  orientation: "portrait" | "landscape";
  /** Margins in millimetres. */
  margins: { top: number; right: number; bottom: number; left: number };
}

export interface PdfRequest {
  suggestedName?: string;
  page: PageSetup;
  title?: string;
  pageNumbers: boolean;
}

export type AiProvider = "anthropic" | "ollama";

export interface AiSettings {
  provider: AiProvider;
  anthropicModel: string;
  ollamaUrl: string;
  ollamaModel: string;
  /** True when an Anthropic API key is saved (the key itself never reaches the renderer). */
  hasApiKey: boolean;
}

export interface AppSettings {
  ai: AiSettings;
  authorName: string;
  autosave: boolean;
  darkMode: boolean;
  spellcheckLanguage: string;
  defaultTheme: string;
  defaultPage: PageSetup;
}

export interface AiRequest {
  id: string;
  /** System instructions for the assistant. */
  system: string;
  /** The user's request, including any selected or document text. */
  prompt: string;
}

export type AiEvent =
  | { id: string; type: "text"; text: string }
  | { id: string; type: "done" }
  | { id: string; type: "error"; message: string };

export type MenuCommand = "saveAndClose";

export interface Api {
  platform: string;
  openFile(path?: string): Promise<OpenedFile | null>;
  saveFile(req: SaveRequest): Promise<SaveResult | null>;
  exportPdf(req: PdfRequest): Promise<string | null>;
  print(page: PageSetup): Promise<boolean>;
  pickImage(): Promise<{ name: string; dataUrl: string } | null>;
  getSettings(): Promise<AppSettings>;
  setSettings(patch: Partial<Omit<AppSettings, "ai">> & { ai?: Partial<AiSettings> }): Promise<AppSettings>;
  setApiKey(key: string | null): Promise<AppSettings>;
  listOllamaModels(url: string): Promise<string[]>;
  aiStart(req: AiRequest): void;
  aiCancel(id: string): void;
  onAiEvent(cb: (e: AiEvent) => void): () => void;
  onMenu(cb: (cmd: MenuCommand) => void): () => void;
  onOpenPath(cb: (path: string) => void): () => void;
  setDirty(dirty: boolean, title: string): void;
  confirmDiscard(): Promise<"save" | "discard" | "cancel">;
  addRecent(path: string): Promise<string[]>;
  getRecent(): Promise<string[]>;
  closeWindow(): void;
  pickDataFile(): Promise<{ name: string; data: string } | null>;
  writeRecovery(json: string | null): Promise<void>;
  readRecovery(): Promise<string | null>;
  addVersion(key: string, json: string): Promise<void>;
  listVersions(key: string): Promise<VersionInfo[]>;
  getVersion(key: string, id: string): Promise<string | null>;
  toggleFullscreen(): void;
  pathForFile(file: File): string;
  openExternal(url: string): void;
}
