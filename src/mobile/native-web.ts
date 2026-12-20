// Stand-in for the Android plugin when the phone build runs in a web browser (used for
// testing the layout). Files download instead of saving in place.
import { WebPlugin } from "@capacitor/core";
import type { AsdNativePlugin, NativeFile } from "./native";
import { pageFetch } from "./native-fetch";

function b64ToBlob(b64: string, type: string) {
  return new Blob([Uint8Array.from(atob(b64), (c) => c.charCodeAt(0))], { type });
}

function download(name: string, blob: Blob) {
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = name;
  a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 5000);
}

export class AsdNativeWeb extends WebPlugin implements Omit<AsdNativePlugin, "addListener"> {
  private files = new Map<string, NativeFile>();
  private ctrls = new Map<string, AbortController>();

  async takeLaunchUri() {
    return { uri: null };
  }

  async openDocument(): Promise<NativeFile> {
    const file = await new Promise<File | null>((resolve) => {
      const input = document.createElement("input");
      input.type = "file";
      input.accept = ".docx,.html,.htm,.md,.markdown,.txt";
      input.onchange = () => resolve(input.files?.[0] ?? null);
      input.addEventListener("cancel", () => resolve(null));
      input.click();
    });
    if (!file) return {};
    const buf = new Uint8Array(await file.arrayBuffer());
    let bin = "";
    for (let i = 0; i < buf.length; i += 0x8000) bin += String.fromCharCode(...buf.subarray(i, i + 0x8000));
    const f = { uri: `web:${Date.now()}`, name: file.name, mimeType: file.type, data: btoa(bin) };
    this.files.set(f.uri, f);
    return f;
  }

  async readDocument(opts: { uri: string }): Promise<NativeFile> {
    const f = this.files.get(opts.uri);
    if (!f) throw new Error("That file isn't available any more.");
    return f;
  }

  async createDocument(opts: { name: string; mimeType: string; data: string }) {
    download(opts.name, b64ToBlob(opts.data, opts.mimeType));
    const uri = `web:${Date.now()}`;
    this.files.set(uri, { uri, name: opts.name, mimeType: opts.mimeType, data: opts.data });
    return { uri, name: opts.name };
  }

  async writeDocument(opts: { uri: string; data: string }) {
    const f = this.files.get(opts.uri);
    const name = f?.name ?? "Document";
    download(name, b64ToBlob(opts.data, f?.mimeType ?? "application/octet-stream"));
    this.files.set(opts.uri, { ...f, uri: opts.uri, name, data: opts.data });
    return { uri: opts.uri, name };
  }

  async share(opts: { name: string; mimeType: string; data: string }) {
    const file = new File([b64ToBlob(opts.data, opts.mimeType)], opts.name, { type: opts.mimeType });
    if (navigator.canShare?.({ files: [file] })) await navigator.share({ files: [file], title: opts.name });
    else download(opts.name, file);
  }

  async openExternal(opts: { url: string }) {
    window.open(opts.url, "_blank", "noopener");
  }

  async minimize() {
    /* nothing to do in a browser */
  }

  async print() {
    window.print();
  }

  async httpStart(opts: { id: string; url: string; method: string; headers: Record<string, string>; body?: string }) {
    const ctrl = new AbortController();
    this.ctrls.set(opts.id, ctrl);
    const res = await pageFetch(opts.url, { method: opts.method, headers: opts.headers, body: opts.body, signal: ctrl.signal });
    const headers: Record<string, string> = {};
    res.headers.forEach((v, k) => (headers[k] = v));
    void (async () => {
      try {
        const reader = res.body?.getReader();
        const dec = new TextDecoder();
        if (reader) {
          for (;;) {
            const { value, done } = await reader.read();
            if (done) break;
            this.notifyListeners("httpChunk", { id: opts.id, data: dec.decode(value, { stream: true }) });
          }
        }
        this.notifyListeners("httpEnd", { id: opts.id });
      } catch (err) {
        this.notifyListeners("httpEnd", { id: opts.id, error: String(err) });
      } finally {
        this.ctrls.delete(opts.id);
      }
    })();
    return { status: res.status, headers };
  }

  async httpCancel(opts: { id: string }) {
    this.ctrls.get(opts.id)?.abort();
  }
}
