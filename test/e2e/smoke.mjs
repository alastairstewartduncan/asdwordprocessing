// End-to-end smoke test: launches the built app, types, formats, saves .docx/.pdf/.odt/.rtf and screenshots.
import { _electron as electron } from "playwright";
import { mkdirSync, statSync, existsSync } from "node:fs";
import path from "node:path";

const out = path.resolve("test-output");
mkdirSync(out, { recursive: true });
const userData = path.join(out, "userdata");

const app = await electron.launch({
  args: [".", "--no-sandbox", `--user-data-dir=${userData}`],
  env: { ...process.env, ASD_E2E_DIR: out, ELECTRON_DISABLE_SECURITY_WARNINGS: "1" },
});
const win = await app.firstWindow();
const errors = [];
win.on("pageerror", (e) => errors.push(String(e)));
win.on("console", (m) => { if (m.type() === "error") errors.push(m.text()); });
await win.setViewportSize({ width: 1500, height: 950 });
await win.waitForSelector(".ProseMirror");
await win.waitForTimeout(500);
// Dismiss any first-run dialog.
await win.keyboard.press("Escape");

const ed = win.locator(".ProseMirror");
await ed.click();
await win.keyboard.press("Control+Alt+1");
await win.keyboard.type("Quarterly Report");
await win.keyboard.press("Enter");
await win.keyboard.type("This report has ");
await win.keyboard.press("Control+b");
await win.keyboard.type("bold text");
await win.keyboard.press("Control+b");
await win.keyboard.type(" and a list:");
await win.keyboard.press("Enter");
await win.click('[data-cmd="para.bullets"]');
await win.keyboard.type("First point");
await win.keyboard.press("Enter");
await win.keyboard.type("Second point");
await win.keyboard.press("Enter");
await win.keyboard.press("Enter");
await win.keyboard.type("Colour me.");
await win.keyboard.press("Shift+Home");
await win.locator(".rb-split .rb-tiny").nth(1).click();
await win.keyboard.press("End");

// Insert a 3x2 table via the editor API (grid picker is hover-driven).
await win.evaluate(() => window.editor.chain().focus().insertTable({ rows: 2, cols: 3, withHeaderRow: true }).insertContent("Cell").run());

// Comment + track changes.
await win.evaluate(() => {
  const e = window.editor;
  e.commands.setTextSelection({ from: 2, to: 11 });
  e.commands.addComment({ id: "c1", author: "Tester", text: "Check this title" });
  e.commands.setTextSelection(e.state.doc.content.size - 1);
  e.commands.setTrackChanges(true);
});
await ed.press("End");
await win.keyboard.type(" Tracked insert.");
const tracked = await win.evaluate(() => JSON.stringify(window.editor.getJSON()).includes('"insertion"'));
console.log("tracked insertion present:", tracked);
await win.evaluate(() => window.editor.commands.setTrackChanges(false));

// Page setup + header/footer.
await win.evaluate(() => {
  document.querySelector('[data-tab="layout"]').click();
});
await win.waitForTimeout(200);
await win.screenshot({ path: path.join(out, "layout-tab.png") });
await win.evaluate(() => document.querySelector('[data-tab="home"]').click());
await win.waitForTimeout(300);
await win.screenshot({ path: path.join(out, "main.png") });

// Save via Ctrl+S (E2E mode saves into test-output without a dialog).
await win.keyboard.press("Control+s");
await win.waitForTimeout(1500);

// Open AI pane and backstage for screenshots
await win.keyboard.press("Control+Shift+A");
await win.waitForTimeout(300);
await win.screenshot({ path: path.join(out, "ai-pane.png") });
await win.keyboard.press("Control+Shift+A");
await win.click(".file-tab");
await win.waitForTimeout(400);
await win.screenshot({ path: path.join(out, "backstage.png") });
await win.keyboard.press("Escape");
await win.click('[data-tab="review"]');
await win.click('[data-cmd="rev.showComments"]');
await win.waitForTimeout(300);
await win.screenshot({ path: path.join(out, "review.png") });

// Dark mode
await win.click('[data-tab="view"]');
await win.click('.rb-panel.active [data-cmd="view.dark"]');
await win.waitForTimeout(400);
await win.screenshot({ path: path.join(out, "dark.png") });
await win.click('.rb-panel.active [data-cmd="view.dark"]');

// PDF
await win.click(".file-tab");
await win.click('[data-bs="export"]');
await win.locator(".bs-tile", { hasText: "PDF" }).click();
await win.waitForTimeout(2500);

for (const label of ["OpenDocument", "Rich Text", "Web page", "Markdown (.md)", "Plain text (.txt)"]) {
  await win.click(".file-tab");
  await win.click('[data-bs="export"]');
  await win.locator(".bs-tile", { hasText: label }).click();
  await win.waitForTimeout(800);
}

// Re-open the saved .docx and check the content survived.
await win.evaluate(() => { window.__opened = null; });
await win.evaluate(async (p) => {
  const file = await window.api.openFile(p);
  window.__opened = file ? file.name : null;
}, path.join(out, "Document1.docx"));
console.log("re-open docx readable:", await win.evaluate(() => window.__opened));

// Track changes: Backspace marks deletion rather than deleting.
await win.evaluate(() => {
  const e = window.editor;
  e.commands.setContent("<p>Hello world</p>");
  e.commands.setTrackChanges(true);
  e.commands.setTextSelection(12);
  e.commands.focus();
});
await win.keyboard.press("Backspace");
await win.keyboard.press("Backspace");
console.log("after tracked backspace:", await win.evaluate(() => window.editor.getHTML()));
await win.evaluate(() => window.editor.commands.rejectAllChanges());
console.log("after reject all:", await win.evaluate(() => window.editor.getHTML()));
await win.evaluate(() => window.editor.commands.setTrackChanges(false));

// AI without a key shows a friendly message.
await win.evaluate(() => window.editor.commands.setContent("<p>teh cat sat</p>"));
await win.keyboard.press("Control+Shift+A");
await win.locator(".chip", { hasText: "Fix spelling" }).click();
await win.waitForTimeout(1500);
console.log("AI status:", await win.locator(".ai-status").innerText());

// Template + ribbon focus behaviour.
await win.click(".file-tab");
await win.locator(".tpl-card", { hasText: "Formal letter" }).click();
await win.waitForTimeout(400);
await win.screenshot({ path: path.join(out, "template.png") });

await app.close();
for (const f of ["Document2.docx", "Document2.pdf", "Document2.odt", "Document2.rtf", "Document2.html", "Document2.md", "Document2.txt", "Document1.docx", "Document1.pdf"]) {
  const p = path.join(out, f);
  if (existsSync(p)) console.log("wrote", f, statSync(p).size, "bytes");
}
console.log("page errors:", errors.length ? errors : "none");
if (errors.length) process.exitCode = 1;
