// End-to-end test of the OpenAI-compatible and Ollama providers against local mock servers.
import { _electron as electron } from "playwright";
import http from "node:http";
import { mkdtempSync } from "node:fs";
import os from "node:os";
import path from "node:path";

const seen = [];
const server = http.createServer((req, res) => {
  let body = "";
  req.on("data", (c) => (body += c));
  req.on("end", () => {
    seen.push({ url: req.url, auth: req.headers.authorization, body });
    if (req.url === "/v1/models") {
      res.setHeader("Content-Type", "application/json");
      res.end(JSON.stringify({ data: [{ id: "mock-writer" }, { id: "text-embedding-3" }, { id: "mock-fast" }] }));
    } else if (req.url === "/v1/chat/completions") {
      res.setHeader("Content-Type", "text/event-stream");
      for (const t of ["Hello ", "from ", "the mock."]) res.write(`data: ${JSON.stringify({ choices: [{ delta: { content: t } }] })}\n\n`);
      res.end("data: [DONE]\n\n");
    } else if (req.url === "/api/tags") {
      res.end(JSON.stringify({ models: [{ name: "gemma3:latest", size: 3.3e9 }] }));
    } else if (req.url === "/api/pull") {
      res.write(JSON.stringify({ status: "pulling", total: 100, completed: 50 }) + "\n");
      res.end(JSON.stringify({ status: "success" }) + "\n");
    } else if (req.url === "/api/chat") {
      res.write(JSON.stringify({ message: { content: "Local " } }) + "\n");
      res.end(JSON.stringify({ message: { content: "gemma reply." }, done: true }) + "\n");
    } else {
      res.statusCode = 404;
      res.end("{}");
    }
  });
});
await new Promise((r) => server.listen(9876, r));

const ud = mkdtempSync(path.join(os.tmpdir(), "asd-ai-"));
const app = await electron.launch({ args: [".", "--no-sandbox", `--user-data-dir=${ud}`], env: { ...process.env, ASD_E2E_DIR: ud } });
const win = await app.firstWindow();
const errors = [];
win.on("pageerror", (e) => errors.push(String(e)));
await win.setViewportSize({ width: 1400, height: 900 });
await win.waitForSelector(".ProseMirror");
await win.waitForTimeout(800);
const fail = (m) => { console.error("FAIL:", m); process.exitCode = 1; };

// Custom OpenAI-compatible provider: set address, load models, pick one, save.
await win.keyboard.press("Control+Shift+A");
await win.click("#ai-provider");
await win.waitForSelector(".ai-prov-box");
const provSel = win.locator("select:has(optgroup)");
await provSel.selectOption("custom");
await win.fill('.ai-prov-box input[placeholder="https://…/v1"]', "http://127.0.0.1:9876/v1");
await win.fill('.ai-prov-box input[type=password]', "test-key-123");
await win.click(".ai-prov-box button:has-text('Load models')");
await win.waitForTimeout(800);
await win.screenshot({ path: "test-output/dbg.png" });
const opts = await win.$$eval(".ai-prov-box select option", (o) => o.map((x) => x.value));
if (!opts.includes("mock-writer") || opts.includes("text-embedding-3")) fail("model list " + opts);
await win.selectOption(".ai-prov-box select", "mock-writer");
await win.screenshot({ path: path.join("test-output", "ai-settings.png") });
await win.click(".dlg button:has-text('Save')");
await win.waitForTimeout(300);
const badge = await win.textContent("#ai-provider");
if (!/mock-writer/.test(badge)) fail("badge " + badge);

await win.fill("#ai-pane textarea", "Say hello");
await win.keyboard.press("Control+Enter");
await win.waitForTimeout(1200);
const out1 = await win.textContent("#ai-pane");
if (!out1.includes("Hello from the mock.")) fail("custom output missing");
const chat = seen.find((s) => s.url === "/v1/chat/completions");
if (!chat || chat.auth !== "Bearer test-key-123" || JSON.parse(chat.body).model !== "mock-writer") fail("chat request " + JSON.stringify(chat));

// Ollama: point at the mock, download a model, then generate.
await win.click("#ai-provider");
await win.waitForSelector(".ai-prov-box");
await provSel.selectOption("ollama");
await win.fill('.ai-prov-box input[placeholder="https://…/v1"]', "http://127.0.0.1:9876");
await win.click(".ai-prov-box button:has-text('Download')");
await win.waitForTimeout(1200);
await win.screenshot({ path: path.join("test-output", "ai-ollama.png") });
await win.click(".dlg button:has-text('Save')");
await win.waitForTimeout(300);
await win.fill("#ai-pane textarea", "Hi");
await win.keyboard.press("Control+Enter");
await win.waitForTimeout(1200);
const out2 = await win.textContent("#ai-pane");
if (!out2.includes("Local gemma reply.")) fail("ollama output missing: " + (await win.textContent("#ai-provider")));
if (!seen.some((s) => s.url === "/api/pull")) fail("no pull");

if (errors.length) fail("page errors " + errors.join("\n"));
console.log(process.exitCode ? "AI provider test FAILED" : "AI provider test passed");
await app.close();
server.close();
