// window.api for the Android app. The editor talks to this exactly as it talks to the
// Electron main process on Windows; here the work is done by the phone instead.
import type { AiEvent, Api, AppSettings, DocFormat, MenuCommand, OpenedFile, SaveFormat, UpdateStatus, OllamaPullProgress } from "../shared/types";
import { listModels, pullOllamaModel, streamAi } from "../main/ai";
import { Native, type NativeFile } from "./native";
import { BINARY_FORMATS, SAVE_FORMATS, formatForName } from "../shared/formats";
import * as settings from "./settings";
import { kvDelete, kvGet, kvKeys, kvSet } from "./store";
import { h, openDialog, toast } from "../renderer/ui/dom";

const REPO = "alastairstewartduncan/asdwordprocessing";

const FORMAT_BY_MIME: Record<string, DocFormat> = {
  "application/vnd.openxmlformats-officedocument.wordprocessingml.document": "docx",
  "application/vnd.openxmlformats-officedocument.wordprocessingml.template": "docx",
  "application/vnd.ms-word.document.macroEnabled.12": "docx",
  "application/vnd.oasis.opendocument.text": "odt",
  "application/rtf": "rtf",
  "text/rtf": "rtf",
  "text/html": "html",
  "text/markdown": "md",
  "text/x-markdown": "md",
  "text/plain": "txt",
  "text/csv": "csv",
  "text/comma-separated-values": "csv",
  "text/tab-separated-values": "csv",
};
export const MIME = Object.fromEntries(Object.entries(SAVE_FORMATS).map(([k, f]) => [k, f.mime])) as Record<SaveFormat | "pdf", string>;
const OPEN_TYPES = [...Object.keys(FORMAT_BY_MIME), "application/msword", "application/octet-stream"];

// ---------- helpers ----------

/** Recent-file entries keep the file's name after "#/" so the list can show it. */
function recentEntry(uri: string, name: string) {
  return `${uri}#/${name}`;
}
function uriOf(path: string) {
  const i = path.indexOf("#/");
  return i >= 0 ? path.slice(0, i) : path;
}

function withExt(name: string, ext: string) {
  return name.replace(/\.[^.\\/]+$/, "") + "." + ext;
}

export function utf8ToBase64(text: string): string {
  const bytes = new TextEncoder().encode(text);
  let bin = "";
  for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  return btoa(bin);
}

function base64ToUtf8(b64: string): string {
  return new TextDecoder().decode(Uint8Array.from(atob(b64), (c) => c.charCodeAt(0)));
}

function toOpened(f: NativeFile): OpenedFile {
  const name = f.name || "Document";
  const ext = (name.match(/\.([^.]+)$/)?.[1] ?? "").toLowerCase();
  if (ext === "doc" || f.mimeType === "application/msword") {
    throw new Error("Old .doc files (Word 97–2003) can't be opened. Open the file in Word and save it as .docx first.");
  }
  const byName = formatForName(name);
  const format = byName ?? FORMAT_BY_MIME[f.mimeType ?? ""];
  if (!format) throw new Error(`This app opens Word, OpenDocument, Rich Text, web page, Markdown, text and CSV files. "${name}" isn't one of those.`);
  const data = f.data ?? "";
  const binary = BINARY_FORMATS.includes(format);
  return {
    path: recentEntry(f.uri!, name),
    name: byName ? name : withExt(name, format),
    format,
    data: binary ? data : base64ToUtf8(data),
    encoding: binary ? "base64" : "utf8",
  };
}

/** Lets the user pick a file with the phone's file picker, without keeping access to it. */
function pickWithInput(accept: string): Promise<File | null> {
  return new Promise((resolve) => {
    const input = h("input", { type: "file", accept, style: "display:none" }) as HTMLInputElement;
    input.addEventListener("change", () => {
      resolve(input.files?.[0] ?? null);
      input.remove();
    });
    input.addEventListener("cancel", () => {
      resolve(null);
      input.remove();
    });
    document.body.append(input);
    input.click();
  });
}

function fileToDataUrl(file: File): Promise<string> {
  return new Promise((resolve, reject) => {
    const r = new FileReader();
    r.onload = () => resolve(String(r.result));
    r.onerror = () => reject(r.error);
    r.readAsDataURL(file);
  });
}

function emitter<T>() {
  const subs = new Set<(v: T) => void>();
  return {
    emit: (v: T) => subs.forEach((cb) => cb(v)),
    on: (cb: (v: T) => void) => {
      subs.add(cb);
      return () => void subs.delete(cb);
    },
  };
}

const aiEvents = emitter<AiEvent>();
const updateEvents = emitter<UpdateStatus>();
const pullEvents = emitter<OllamaPullProgress>();
const openPathEvents = emitter<string>();
const menuEvents = emitter<MenuCommand>();
const aiJobs = new Map<string, AbortController>();

function friendlyError(err: unknown): string {
  const status = (err as { status?: number })?.status;
  if (err instanceof Error && err.name === "AiError") return err.message;
  if (status === 401) return "The API key was rejected. Check it in AI ▸ AI Settings.";
  if (status === 429) return "Too many requests right now. Wait a moment and try again.";
  if (status && status >= 500) return "The AI service is having trouble. Try again shortly.";
  const msg = err instanceof Error ? err.message : String(err);
  if (/fetch failed|network|connect|resolve host|timeout/i.test(msg)) return "Couldn't reach the AI service. Check your internet connection, or that your local AI app is running and reachable from the phone.";
  return msg;
}

function hashKey(key: string): string {
  let h1 = 0x811c9dc5;
  for (let i = 0; i < key.length; i++) {
    h1 ^= key.charCodeAt(i);
    h1 = Math.imul(h1, 0x01000193);
  }
  return (h1 >>> 0).toString(16).padStart(8, "0");
}

function newer(a: string, b: string): boolean {
  const pa = a.replace(/^v/, "").split(/[.-]/).map((x) => parseInt(x, 10) || 0);
  const pb = b.replace(/^v/, "").split(/[.-]/).map((x) => parseInt(x, 10) || 0);
  for (let i = 0; i < 3; i++) if ((pa[i] ?? 0) !== (pb[i] ?? 0)) return (pa[i] ?? 0) > (pb[i] ?? 0);
  return false;
}

async function checkUpdates(): Promise<UpdateStatus> {
  try {
    const res = await fetch(`https://api.github.com/repos/${REPO}/releases/latest`, {
      headers: { Accept: "application/vnd.github+json" },
      signal: AbortSignal.timeout(15000),
    });
    if (res.status === 404) return { state: "none", version: __APP_VERSION__, message: `You have the latest version (${__APP_VERSION__}).` };
    if (!res.ok) throw new Error(`GitHub returned ${res.status}`);
    const rel = (await res.json()) as { tag_name: string; html_url: string; assets?: { name: string; browser_download_url: string }[] };
    const version = rel.tag_name.replace(/^v/, "");
    const apk = rel.assets?.find((a) => /\.apk$/i.test(a.name));
    if (!newer(version, __APP_VERSION__) || !apk) {
      return { state: "none", version: __APP_VERSION__, message: `You have the latest version (${__APP_VERSION__}).` };
    }
    return { state: "portable", version, url: apk.browser_download_url };
  } catch (err) {
    return { state: "error", message: err instanceof Error ? err.message : String(err) };
  }
}

// ---------- printing ----------

let printing = false;

async function nativePrint(name: string, page: { size: string; orientation: string }) {
  if (printing) return;
  printing = true;
  try {
    // Let the print layout apply before Android captures the page.
    await new Promise((r) => setTimeout(r, 150));
    await Native.print({ name: name.replace(/\.[^.]+$/, ""), size: page.size, orientation: page.orientation });
  } finally {
    printing = false;
  }
}

// ---------- the API ----------

export const androidApi: Api = {
  platform: "android",

  async openFile(path) {
    const f = path ? await Native.readDocument({ uri: uriOf(path) }) : await Native.openDocument({ mimeTypes: OPEN_TYPES });
    if (!f.uri) return null;
    return toOpened(f);
  },

  async saveFile(req) {
    const data = req.encoding === "base64" ? req.data : utf8ToBase64(req.data);
    if (req.path) {
      const res = await Native.writeDocument({ uri: uriOf(req.path), data });
      return { path: recentEntry(res.uri, res.name), name: res.name, format: req.format };
    }
    const res = await Native.createDocument({ name: withExt(req.suggestedName || "Document", req.format), mimeType: MIME[req.format], data });
    if (!res.uri) return null;
    const name = res.name || withExt(req.suggestedName || "Document", req.format);
    return { path: recentEntry(res.uri, name), name, format: req.format };
  },

  async exportPdf(req) {
    toast("Choose “Save as PDF” as the printer to make a PDF.", 4500);
    await nativePrint(req.suggestedName || "Document", req.page);
    return null;
  },

  async print(req) {
    try {
      await nativePrint(document.title || "Document", req.page);
      return { ok: true };
    } catch (err) {
      return { ok: false, reason: err instanceof Error ? err.message : String(err) };
    }
  },

  async printPreview() {
    // Android's print screen has its own preview.
    throw new Error("unavailable");
  },

  async listPrinters() {
    return [];
  },

  async printViaPdf(req) {
    await nativePrint(req.suggestedName || "Document", req.page);
    return "";
  },

  async pickImage() {
    const file = await pickWithInput("image/*");
    if (!file) return null;
    return { name: file.name, dataUrl: await fileToDataUrl(file) };
  },

  getSettings: () => settings.getSettings(),
  setSettings: (patch) => settings.updateSettings(patch),
  async setApiKey(provider, key) {
    await settings.setApiKey(provider, key);
    return settings.getSettings();
  },
  listModels: (provider, opts) => listModels(provider, opts ?? {}),
  pullOllamaModel: (model, url) => pullOllamaModel(model, url, (p) => pullEvents.emit(p)),
  onOllamaPull: (cb) => pullEvents.on(cb),

  async checkForUpdates() {
    const s = await checkUpdates();
    return s;
  },
  installUpdate() {
    /* updates are downloaded from the "portable" bar's link */
  },
  onUpdateStatus: (cb) => updateEvents.on(cb),
  appVersion: async () => __APP_VERSION__,

  aiStart(req) {
    const ctrl = new AbortController();
    aiJobs.set(req.id, ctrl);
    streamAi(req, ctrl.signal, (text) => aiEvents.emit({ id: req.id, type: "text", text }))
      .then(() => aiEvents.emit({ id: req.id, type: "done" }))
      .catch((err: unknown) => {
        if (ctrl.signal.aborted) aiEvents.emit({ id: req.id, type: "done" });
        else aiEvents.emit({ id: req.id, type: "error", message: friendlyError(err) });
      })
      .finally(() => aiJobs.delete(req.id));
  },
  aiCancel: (id) => aiJobs.get(id)?.abort(),
  onAiEvent: (cb) => aiEvents.on(cb),
  onMenu: (cb) => menuEvents.on(cb),
  onOpenPath: (cb) => openPathEvents.on(cb),

  setDirty(dirty, title) {
    document.title = `${dirty ? "• " : ""}${title} – A.S.D Wordprocessing`;
  },

  async confirmDiscard() {
    const d = openDialog(
      "Unsaved changes",
      h("p", {}, "Do you want to save your changes to this document? Your changes will be lost if you don't save them."),
      [
        { label: "Cancel", value: "cancel" },
        { label: "Don't save", value: "discard" },
        { label: "Save", value: "save", primary: true },
      ],
      { width: 420 },
    );
    const v = await d.result;
    return v === "save" || v === "discard" ? v : "cancel";
  },

  addRecent: (p) => settings.addRecent(p),
  getRecent: () => settings.getRecent(),
  closeWindow: () => void Native.minimize(),

  async pickDataFile() {
    const file = await pickWithInput(".csv,.tsv,.xlsx,text/csv,text/tab-separated-values,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
    if (!file) return null;
    const url = await fileToDataUrl(file);
    return { name: file.name, data: url.slice(url.indexOf(",") + 1) };
  },

  async writeRecovery(json) {
    if (json === null) await kvDelete("recovery");
    else await kvSet("recovery", json);
  },
  async readRecovery() {
    return (await kvGet<string>("recovery")) ?? null;
  },

  async addVersion(key, json) {
    const prefix = `ver:${hashKey(key)}:`;
    await kvSet(`${prefix}${Date.now()}`, json);
    const keys = (await kvKeys(prefix)).sort();
    for (const old of keys.slice(0, Math.max(0, keys.length - 50))) await kvDelete(old);
  },
  async listVersions(key) {
    const prefix = `ver:${hashKey(key)}:`;
    const keys = (await kvKeys(prefix)).sort().reverse();
    return Promise.all(
      keys.map(async (k) => {
        const ts = parseInt(k.slice(prefix.length), 10);
        const json = (await kvGet<string>(k)) ?? "";
        return { id: `${ts}.json`, date: new Date(ts).toISOString(), size: json.length };
      }),
    );
  },
  async getVersion(key, id) {
    const m = id.match(/^(\d+)\.json$/);
    if (!m) return null;
    return (await kvGet<string>(`ver:${hashKey(key)}:${m[1]}`)) ?? null;
  },

  toggleFullscreen() {
    if (document.fullscreenElement) void document.exitFullscreen().catch(() => undefined);
    else void document.documentElement.requestFullscreen?.().catch(() => undefined);
  },
  pathForFile: () => "",
  openExternal(url) {
    if (/^https?:\/\//i.test(url)) void Native.openExternal({ url });
  },
};

// ---------- things the phone does on its own ----------

/** Documents opened from other apps (Files, Gmail, Drive…). */
export async function watchIncomingFiles() {
  await Native.addListener("openUri", (e) => openPathEvents.emit(e.uri));
  const { uri } = await Native.takeLaunchUri();
  if (uri) openPathEvents.emit(uri);
}

/** Checks GitHub for a newer phone app a little after start-up. */
export function scheduleUpdateCheck() {
  setTimeout(async () => {
    const s = await checkUpdates();
    if (s.state === "portable") updateEvents.emit(s);
  }, 8000);
}

/** Shares the current document through the phone's share sheet (email, WhatsApp, Drive…). */
export async function shareDocument(name: string, format: SaveFormat, data: string, encoding: "base64" | "utf8") {
  await Native.share({
    name: withExt(name || "Document", format),
    mimeType: MIME[format],
    data: encoding === "base64" ? data : utf8ToBase64(data),
  });
}

export type { AppSettings };
