// End-to-end test of equations, charts, shapes, text wrapping and header pictures.
import { _electron as electron } from "playwright";
import { mkdirSync, mkdtempSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import assert from "node:assert/strict";

const out = path.resolve("test-output/objects");
mkdirSync(out, { recursive: true });
const app = await electron.launch({
  args: [".", "--no-sandbox", `--user-data-dir=${mkdtempSync(path.join(os.tmpdir(), "asd-objects-"))}`],
  env: { ...process.env, ASD_E2E_DIR: out, ELECTRON_DISABLE_SECURITY_WARNINGS: "1" },
});
const win = await app.firstWindow();
const errors = [];
win.on("pageerror", (e) => errors.push(String(e.stack)));
win.on("console", (m) => { if (m.type() === "error") errors.push(m.text()); });
await win.setViewportSize({ width: 1500, height: 1000 });
await win.waitForSelector(".ProseMirror");
await win.waitForTimeout(500);
win.setDefaultTimeout(5000);
const ev = (f, a) => win.evaluate(f, a);
const json = () => ev(() => window.editor.getJSON().content);
const ribbon = async (id) => { await win.click('[data-tab="insert"]'); await win.click(`.rb-panel.active [data-cmd="${id}"]`); };
const ok = () => win.locator(".dlg .btn.primary").click();
const png = await ev(() => {
  const c = document.createElement("canvas");
  c.width = 300; c.height = 200;
  const x = c.getContext("2d");
  x.fillStyle = "#2a7"; x.fillRect(0, 0, 300, 200);
  return c.toDataURL();
});
await app.evaluate(({ ipcMain }, dataUrl) => {
  ipcMain.removeHandler("file:pickImage");
  ipcMain.handle("file:pickImage", () => ({ name: "logo.png", dataUrl }));
  ipcMain.removeHandler("doc:confirmDiscard");
  ipcMain.handle("doc:confirmDiscard", () => "discard");
}, png);

// ----- equation: buttons fill it in, mistakes are caught, double-click edits it -----
await ribbon("ins.equation");
await win.locator('.eq-piece').first().click();
await win.keyboard.type("a");
await win.locator(".dlg .btn.primary").click();
assert.match(await win.locator(".dlg [role=status]").innerText(), /empty boxes/);
await win.locator(".eq-input").press("Tab");
await win.keyboard.type("b");
await ok();
let doc = await json();
assert.deepEqual([doc[0].attrs.textAlign, doc[0].content[0].attrs], ["center", { latex: "\\frac{a}{b}", display: true }]);
await win.locator(".equation").dblclick();
await win.locator(".eq-input").fill("E = mc^2");
await ok();
assert.equal((await json())[0].content[0].attrs.latex, "E = mc^2");

// ----- chart -----
await ev(() => window.editor.commands.setContent("<p>Start</p>"));
await ribbon("ins.chart");
await win.locator(".chart-grid input").nth(3).fill("£1,250");
await win.locator(".dlg select").first().selectOption("line");
await ok();
let chart = (await json()).find((n) => n.type === "chart");
assert.equal(chart.attrs.data.kind, "line");
assert.equal(chart.attrs.data.series[0].values[0], 1250);
await win.locator("img[data-chart]").dblclick();
await win.locator(".dlg input").first().fill("Renamed");
await ok();
assert.equal((await json()).find((n) => n.type === "chart").attrs.data.title, "Renamed");

// A chart made from the table the cursor is in.
await ev(() => { window.editor.commands.setContent("<table><tr><th>City</th><th>People</th></tr><tr><td>Leeds</td><td>800</td></tr></table><p>x</p>"); window.editor.commands.setTextSelection(5); });
await ribbon("ins.chart");
await ok();
chart = (await json()).find((n) => n.type === "chart");
assert.deepEqual([chart.attrs.data.labels, chart.attrs.data.series], [["Leeds"], [{ name: "People", values: [800] }]]);

// ----- shapes and wrapping -----
const lorem = "The quick brown fox jumps over the lazy dog while the band plays on. ".repeat(5);
await ev((t) => { window.editor.commands.setContent(`<p></p><p>${t}</p><p>Last</p>`); window.editor.commands.focus("start"); }, lorem);
await win.click('[data-tab="insert"]');
await win.locator('.rb-panel.active button', { hasText: "Shapes" }).click();
await win.locator('.shape-btn[title="Oval"]').click();
await win.locator("img[data-shape]").dblclick();
await win.locator(".dlg textarea").fill("Hello");
await ok();
await win.locator("img[data-shape]").click();
await win.locator('.rb-panel.active button', { hasText: "Wrap Text" }).click();
await win.locator(".popup-item", { hasText: "On the left" }).click();
await win.waitForTimeout(400);
const beside = await ev(() => {
  const s = document.querySelector("img[data-shape]").getBoundingClientRect();
  const p = [...document.querySelectorAll(".ProseMirror p")].find((x) => x.textContent.startsWith("The quick"));
  const r = document.createRange(); r.selectNodeContents(p);
  const b = r.getClientRects()[0];
  return b.left >= s.right && b.top < s.bottom;
});
assert.ok(beside, "text should sit beside the shape");

// ----- logo in the header -----
await ribbon("ins.headerFooter");
await win.locator(".dlg input").first().fill("Acme Ltd");
await win.locator(".dlg .btn", { hasText: "Add a picture or logo" }).first().click();
await win.waitForSelector(".hf-pic img");
await ok();
await win.waitForTimeout(500);
assert.equal(await win.locator(".header-area img").count(), 1);
await win.screenshot({ path: path.join(out, "objects.png") });

// ----- every file that can be opened again gives the same things back -----
const count = () => ev(() => ({ shapes: document.querySelectorAll("img[data-shape]").length, pictures: document.querySelectorAll(".ProseMirror img:not(.ProseMirror-separator)").length, wrapped: document.querySelectorAll('.ProseMirror img[data-wrap="left"]').length, equations: [...document.querySelectorAll(".equation")].map((x) => x.dataset.equation), logo: document.querySelectorAll(".header-area img").length }));
await ev(() => window.editor.chain().focus("end").insertEquation("x^{2}", false).run());
for (const label of ["Word document", "OpenDocument", "PDF"]) {
  await win.click(".file-tab");
  await win.click('[data-bs="export"]');
  await win.locator(".bs-tile", { hasText: label }).first().click();
  await win.waitForTimeout(label === "PDF" ? 2500 : 1000);
}
const open = async (f) => {
  await app.evaluate(({ BrowserWindow }, p) => BrowserWindow.getAllWindows()[0].webContents.send("open-path", p), path.join(out, f));
  await win.waitForTimeout(1200);
  assert.equal(await win.locator(".dlg").count(), 0);
};
await open("Document1.docx");
assert.deepEqual(await count(), { shapes: 1, pictures: 1, wrapped: 1, equations: ["x^{2}"], logo: 1 });
await open("Document1.odt");
assert.deepEqual(await count(), { shapes: 0, pictures: 1, wrapped: 1, equations: ["x^{2}"], logo: 0 });

await app.close();
console.log("page errors:", errors.length ? errors : "none");
if (errors.length) process.exitCode = 1;
