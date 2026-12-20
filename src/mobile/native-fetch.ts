// A fetch() that sends requests from Android instead of the web page. AI services don't
// accept calls from web pages (CORS), and local servers on the network use plain http.
// Responses stream, so AI replies appear as they are written.
import { Native } from "./native";

type Sink = { controller: ReadableStreamDefaultController<Uint8Array>; done: boolean };
const sinks = new Map<string, Sink>();
const encoder = new TextEncoder();
let listening: Promise<unknown> | null = null;
let counter = 0;

function listen() {
  listening ??= Promise.all([
    Native.addListener("httpChunk", (e) => {
      const s = sinks.get(e.id);
      if (s && !s.done) s.controller.enqueue(encoder.encode(e.data));
    }),
    Native.addListener("httpEnd", (e) => {
      const s = sinks.get(e.id);
      sinks.delete(e.id);
      if (!s || s.done) return;
      s.done = true;
      if (e.error) s.controller.error(new TypeError(`Network error: ${e.error}`));
      else s.controller.close();
    }),
  ]);
  return listening;
}

async function bodyText(body: BodyInit | null | undefined): Promise<string | undefined> {
  if (body == null) return undefined;
  if (typeof body === "string") return body;
  if (body instanceof URLSearchParams) return body.toString();
  if (body instanceof Blob) return body.text();
  if (body instanceof ArrayBuffer || ArrayBuffer.isView(body)) return new TextDecoder().decode(body as ArrayBuffer);
  return new Response(body as BodyInit).text();
}

export async function nativeFetch(input: RequestInfo | URL, init: RequestInit = {}): Promise<Response> {
  await listen();
  const req = input instanceof Request ? input : null;
  const url = req ? req.url : String(input);
  const method = (init.method || req?.method || "GET").toUpperCase();
  const headers: Record<string, string> = {};
  new Headers(req?.headers ?? undefined).forEach((v, k) => (headers[k] = v));
  new Headers(init.headers ?? undefined).forEach((v, k) => (headers[k] = v));
  const body = await bodyText(init.body ?? (req && method !== "GET" && method !== "HEAD" ? await req.text() : undefined));
  const signal = init.signal ?? req?.signal ?? undefined;
  if (signal?.aborted) throw signal.reason ?? new DOMException("Aborted", "AbortError");

  const id = `r${Date.now().toString(36)}${++counter}`;
  let sink!: Sink;
  const stream = new ReadableStream<Uint8Array>({
    start(controller) {
      sink = { controller, done: false };
      sinks.set(id, sink);
    },
    cancel() {
      sink.done = true;
      sinks.delete(id);
      void Native.httpCancel({ id });
    },
  });
  const onAbort = () => {
    void Native.httpCancel({ id });
    if (!sink.done) {
      sink.done = true;
      sinks.delete(id);
      sink.controller.error(signal?.reason ?? new DOMException("Aborted", "AbortError"));
    }
  };
  signal?.addEventListener("abort", onAbort, { once: true });

  let head: { status: number; headers: Record<string, string> };
  try {
    head = await Promise.race([
      Native.httpStart({ id, url, method, headers, body }),
      new Promise<never>((_, reject) => signal?.addEventListener("abort", () => reject(signal.reason ?? new DOMException("Aborted", "AbortError")), { once: true })),
    ]);
  } catch (err) {
    sinks.delete(id);
    if (signal?.aborted) throw err;
    throw new TypeError(`fetch failed: ${err instanceof Error ? err.message : String(err)}`);
  }
  const noBody = head.status === 204 || head.status === 205 || head.status === 304 || method === "HEAD";
  if (noBody) {
    // The stream isn't used; let the native side's end event find nothing.
    sinks.delete(id);
  }
  const res = new Response(noBody ? null : stream, { status: head.status, headers: head.headers });
  Object.defineProperty(res, "url", { value: url });
  return res;
}

/** Sends web requests through Android; requests for the app's own files stay in the page. */
/** The browser's own fetch, from before installNativeFetch replaced it. */
export const pageFetch: typeof fetch = globalThis.fetch.bind(globalThis);

export function installNativeFetch() {
  globalThis.fetch = ((input: RequestInfo | URL, init?: RequestInit) => {
    const url = input instanceof Request ? input.url : String(input);
    if (/^https?:\/\//i.test(url) && !url.startsWith(location.origin)) return nativeFetch(input, init);
    return pageFetch(input, init);
  }) as typeof fetch;
}
