// End-to-end test of the page view, Word round trip, footnotes, contents table, Editor and save protection.
import { _electron as electron } from "playwright";
import JSZip from "jszip";
import { mkdirSync, mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import assert from "node:assert/strict";

const out = path.resolve("test-output/pages");
mkdirSync(out, { recursive: true });
const app = await electron.launch({
  args: [".", "--no-sandbox", `--user-data-dir=${mkdtempSync(path.join(os.tmpdir(), "asd-pages-"))}`],
  env: { ...process.env, ASD_E2E_DIR: out, ELECTRON_DISABLE_SECURITY_WARNINGS: "1" },
});
const win = await app.firstWindow();
const errors = [];
win.on("pageerror", (e) => errors.push(String(e.stack)));
win.on("console", (m) => { if (m.type() === "error") errors.push(m.text()); });
await win.setViewportSize({ width: 1500, height: 1000 });
await win.waitForSelector(".ProseMirror");
await win.waitForTimeout(500);
const ev = (f, a) => win.evaluate(f, a);
const html = () => ev(() => window.editor.getHTML());
const shot = (n) => win.screenshot({ path: path.join(out, `${n}.png`) });
const settle = () => win.waitForTimeout(900);
const open = async (p) => {
  await app.evaluate(({ BrowserWindow }, f) => BrowserWindow.getAllWindows()[0].webContents.send("open-path", f), p);
  await win.waitForTimeout(700);
};
const exportAs = async (label, wait = 900) => {
  await win.click(".file-tab");
  await win.click('[data-bs="export"]');
  await win.locator(".bs-tile", { hasText: label }).click();
  await win.waitForTimeout(wait);
};

// ----- pages -----
const lorem = "The quick brown fox jumps over the lazy dog while the band plays on. ".repeat(6);
await ev((t) => {
  const para = Array.from({ length: 30 }, (_, i) => `<p>${i} ${t}</p>`).join("");
  window.editor.commands.setContent(`<nav data-toc="" data-items="[]"></nav><h1>Start</h1>${para}<h1>Middle</h1><p>Text</p><div data-page-break=""></div><h2>After the break</h2><p>End.</p>`);
}, lorem);
await settle();
const layout = await ev(() => {
  const top = document.querySelector("#editor-host .ProseMirror").getBoundingClientRect().top;
  const sheets = [...document.querySelectorAll(".sheet")].map((s) => s.getBoundingClientRect());
  // Every line of text must sit on a sheet, inside its margins.
  const stray = [];
  document.querySelectorAll(".ProseMirror p, .ProseMirror h1, .ProseMirror h2").forEach((p) => {
    const r = document.createRange();
    r.selectNodeContents(p);
    for (const b of r.getClientRects()) if (b.height && !sheets.some((s) => b.top >= s.top + 90 && b.bottom <= s.bottom - 90)) stray.push(p.textContent.slice(0, 20));
  });
  return { sheets: sheets.length, stray, status: document.getElementById("st-pages").textContent, toc: [...document.querySelectorAll(".toc-item")].map((t) => t.innerText.replace(/\s+/g, " ").trim()), top };
});
console.log("layout:", JSON.stringify(layout));
assert.ok(layout.sheets >= 4);
assert.deepEqual(layout.stray, []);
assert.match(layout.toc[2], new RegExp(`After the break ${layout.sheets}$`));

// "New page before" starts the paragraph on the next sheet.
const moved = await ev(() => {
  const ed = window.editor, last = () => [...document.querySelectorAll(".ProseMirror p")].at(-1).getBoundingClientRect().top;
  const before = last();
  ed.chain().setTextSelection(ed.state.doc.content.size - 2).setParagraphFormat({ pageBreakBefore: true }).run();
  const after = last();
  ed.commands.undo();
  return after - before;
});
assert.ok(moved > 500, `moved ${moved}`);
await settle();

// The contents table follows the document by itself, and doesn't use up an undo step.
await ev(() => window.editor.chain().insertContentAt(window.editor.state.doc.content.size, "<h1>Added later</h1>").run());
await settle();
assert.match(await ev(() => document.querySelector(".toc").innerText), /Added later/);
await ev(() => window.editor.commands.undo());
await settle();
assert.doesNotMatch(await ev(() => document.querySelector(".toc").innerText), /Added later/);

// The cursor moves from one page to the next.
const cross = await ev(() => {
  const ed = window.editor, tops = [];
  ed.state.doc.descendants((n, pos) => { if (n.isTextblock) tops.push([pos + 1, ed.view.coordsAtPos(pos + 1).top]); });
  const i = tops.findIndex((t, k) => k && t[1] - tops[k - 1][1] > 300);
  ed.chain().focus().setTextSelection(tops[i][0] - 2).run();
  return tops[i][0];
});
await win.keyboard.press("ArrowRight");
await win.keyboard.press("ArrowRight");
assert.ok(Math.abs((await ev(() => window.editor.state.selection.from)) - cross) <= 1);
await win.keyboard.type("Typed here. ");
assert.match(await html(), /Typed here\. /);

// ----- headers, footers, first page, PDF -----
await win.click('[data-tab="insert"]');
await win.click('.rb-panel.active [data-cmd="ins.headerFooter"]');
await win.locator(".dlg input").nth(0).fill('Smith "&" Sons');
await win.locator(".dlg input").nth(1).fill("Sheet {PAGE} / {PAGES}");
await win.locator(".dlg label", { hasText: "Different first page" }).locator("input").check();
await win.locator(".dlg label", { hasText: "First page header" }).locator("input").fill("Letterhead");
await win.locator(".dlg .btn.primary").click();
await settle();
const hf = await ev(() => [...document.querySelectorAll(".hf-area")].map((x) => x.textContent));
assert.deepEqual(hf.slice(0, 4), ["Letterhead", "", 'Smith "&" Sons', `Sheet 2 / ${layout.sheets}`]);
await ev(() => document.getElementById("canvas").scrollTo(0, 800));
await win.waitForTimeout(200);
await shot("page-view");
await exportAs("PDF", 2500);

// ----- paragraph formatting and Tab -----
await ev(() => { window.editor.commands.setContent("<p>First</p><p>Second</p>"); window.editor.commands.focus("start"); });
await win.keyboard.press("Tab");
assert.match(await html(), /^<p>\tFirst<\/p>/);
await win.click('[data-tab="home"]');
await win.click('.rb-panel.active [data-cmd="para.indent"]');
assert.match(await html(), /margin-left: 36pt/);
await win.keyboard.press("Shift+Tab");
assert.doesNotMatch(await html(), /margin-left/);

// ----- footnotes -----
await win.keyboard.press("End");
await win.keyboard.press("Control+Alt+f");
await win.locator(".dlg textarea").fill("The source");
await win.locator(".dlg .btn.primary").click();
await win.waitForTimeout(200);
assert.match(await html(), /data-footnote="The source"/);
assert.equal(await win.locator(".footnote-row").innerText(), "1 The source");
await win.locator(".footnote-row").click();
await win.locator(".dlg textarea").fill("Changed");
await win.locator(".dlg .btn.primary").click();
assert.match(await html(), /data-footnote="Changed"/);

// ----- Editor (offline check) -----
await ev(() => window.editor.commands.setContent('<p>I could of <strong>gone to the the</strong> theater.</p><h1>One</h1><h3>Three</h3>'));
await win.keyboard.press("F7");
await win.waitForTimeout(200);
await shot("editor-check");
assert.match(await win.locator(".dlg").innerText(), /jumps from Heading 1 to Heading 3/);
await win.locator(".dlg .btn", { hasText: "Fix all" }).click();
await win.keyboard.press("Escape");
assert.match(await html(), /^<p>I could have <strong>gone to the<\/strong> theatre\.<\/p>/);

// ----- Word round trip through the real app -----
const rich =
  '<p data-style="title">Plan</p><h1>Aims</h1><p style="text-align: justify; margin-left: 36pt; line-height: calc(1.5 * var(--lf, 1.2))">Plain <span style="font-family: Georgia; font-size: 14pt; color: #c00000">styled</span> <ins data-author="Jo" data-date="2026-01-01T00:00:00Z">new</ins><del data-author="Jo" data-date="2026-01-01T00:00:00Z">old</del> <span data-comment-id="c1" data-author="Jo" data-date="2026-01-01T00:00:00Z" data-text="Why?">noted</span><sup data-footnote="A note"></sup></p>' +
  '<ol type="a" start="3"><li><p>x</p><ul><li><p>y</p></li></ul></li></ol><table><tbody><tr><th colwidth="150"><p>H</p></th><th colwidth="250"><p>I</p></th></tr><tr><td colspan="2" colwidth="150,250" style="background-color: #dbe7f6"><p>wide</p></td></tr></tbody></table><p>End</p>';
await ev((h) => window.editor.commands.setContent(h), rich);
await settle();
const before = await html();
for (const part of ['class="tc-ins"', 'class="tc-del"', "comment-mark", 'data-style="title"', "font-size: 14pt", "colwidth", 'start="3"', "data-footnote"]) assert.ok(before.includes(part), part);
await win.keyboard.press("Control+s");
await win.waitForTimeout(1000);
const saved = await ev(() => document.getElementById("title-text").textContent.split(" ·")[0]);
await open(path.join(out, saved));
await settle();
const norm = (h) => h.replace(/data-comment-id="[^"]*"/g, "").replace(/ title="[^"]*"/g, "").replace(/\.000Z/g, "Z").replace(/rgb\(192, 0, 0\)/g, "#c00000").replace(/rgb\(219, 231, 246\)/g, "#dbe7f6");
assert.equal(norm(await html()), norm(before));
console.log("Word round trip: identical");
await shot("round-trip");

// ----- a file with parts the app can't keep is never overwritten without asking -----
const zip = await JSZip.loadAsync(readFileSync(path.join(out, saved)));
const xml = await zip.file("word/document.xml").async("string");
zip.file("word/document.xml", xml.replace("</w:body>", '<w:p><w:r><w:drawing><c:chart xmlns:c="c"/></w:drawing></w:r></w:p></w:body>'));
const chart = path.join(out, "chart.docx");
writeFileSync(chart, await zip.generateAsync({ type: "nodebuffer" }));
const original = readFileSync(chart);
await open(chart);
await ev(() => window.editor.commands.insertContent("edit"));
await win.keyboard.press("Control+s");
await win.waitForTimeout(400);
assert.match(await win.locator(".dlg").innerText(), /Keep your original file\?[\s\S]*charts/);
await win.locator(".dlg .btn", { hasText: "Cancel" }).click();
await win.waitForTimeout(300);
assert.ok(readFileSync(chart).equals(original));
console.log("original protected: yes");

await app.close();
console.log("page errors:", errors.length ? errors : "none");
if (errors.length) process.exitCode = 1;
