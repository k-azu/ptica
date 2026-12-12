import assert from "node:assert/strict";
import { mkdirSync, writeFileSync } from "node:fs";
import { getTextBody } from "../../../packages/extension-office/src/app-api.ts";
import { loadDocument, saveDocument } from "../../../packages/extension-office/src/document.ts";
import {
  createEmptyDeck,
  createFrame,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  points,
} from "../../../packages/extension-office/src/model.ts";
import { exportPptx, exportPptxParts, importPptx } from "../../../packages/extension-office/src/pptx.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1440, height: 1000 } });

test("bullet-check", async ({ context }) => {
  const deck = createEmptyDeck();
  const table = createTable("table", createFrame(points(60), points(250), points(400), points(80)), 1, 2);
  deck.slides.push(
    createSlide("s", [createTextBox("t", createFrame(points(60), points(60), points(400), points(180)), createTextBody([])), table]),
  );
  const url = serverURL("playground");

  const page = await context.newPage();
  const errors: string[] = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.goto(url);
  await page.evaluate((deck) => {
    const pg = window.playground;
    pg.replaceDocument(deck, {});
    pg.canvas.startEditing("t");
  }, deck);
  const state = () => page.evaluate(() => window.playground.canvas.editor.deck);
  const paragraphs = async () => getTextBody(await state(), "t").paragraphs;
  const markers = () => page.locator('.pg-canvas [data-element-id="t"] .cx-bullet').allTextContents();
  await page.keyboard.type("1. ");
  assert.deepEqual((await paragraphs())[0]!.bullet, { kind: "number", scheme: "arabicPeriod", startAt: 1, restart: true });
  await page.keyboard.press("Control+z");
  assert.equal((await paragraphs())[0]!.bullet.kind, "none");
  assert.deepEqual((await paragraphs())[0]!.inlines.map((i) => (i.type === "text" ? i.text : "\n")).join(""), "1.");
  await page.keyboard.press("Control+Shift+z");
  await page.keyboard.type("First");
  await page.keyboard.press("Enter");
  await page.keyboard.type("Second");
  assert.deepEqual(await markers(), ["1.", "2."]);
  await page.keyboard.press("Home");
  const beforeIndent = await state();
  await page.keyboard.press("Tab");
  assert.deepEqual(
    (await paragraphs()).map((p) => p.level),
    [0, 1],
  );
  assert.deepEqual(await markers(), ["1.", "1."]);
  assert.equal((await paragraphs())[1]!.marginLeft, points(63));
  assert.equal(await page.evaluate(() => document.activeElement?.getAttribute("contenteditable")), "true");
  const indented = await state();
  await page.keyboard.press("Control+z");
  assert.deepEqual(await state(), beforeIndent);
  await page.keyboard.press("Control+Shift+z");
  assert.deepEqual(await state(), indented);
  await page.keyboard.press("Shift+Tab");
  assert.deepEqual(
    (await paragraphs()).map((p) => p.level),
    [0, 0],
  );
  await page.keyboard.press("Control+End");
  await page.keyboard.press("Control+Shift+Home");
  const selectedText = () =>
    page.evaluate(() => {
      const content = window.getSelection()!.getRangeAt(0).cloneContents();
      for (const node of content.querySelectorAll(".cx-bullet, [data-end]")) node.remove();
      return content.textContent;
    });
  const selectionBefore = await selectedText();
  await page.keyboard.press("Tab");
  assert.deepEqual(
    (await paragraphs()).map((p) => p.level),
    [1, 1],
  );
  assert.equal(await selectedText(), selectionBefore);
  assert.equal(await page.evaluate(() => window.getSelection()!.direction), "backward");
  await page.keyboard.press("Shift+Tab");
  await page.keyboard.press("ArrowRight");
  await page.keyboard.press("Shift+Enter");
  await page.keyboard.type("continued");
  assert.equal((await paragraphs()).length, 2);
  await page.keyboard.press("Enter");
  await page.keyboard.press("Enter");
  assert.deepEqual(
    (await paragraphs()).map((p) => p.bullet.kind),
    ["number", "number", "none"],
  );
  await page.keyboard.type("- ");
  await page.keyboard.type("Third");
  assert.deepEqual(await markers(), ["1.", "2.", "•"]);
  await page.keyboard.press("Home");
  await page.keyboard.press("Backspace");
  assert.equal((await paragraphs())[2]!.bullet.kind, "none");
  assert.equal((await paragraphs())[2]!.inlines[0]!.type, "text");
  await page.keyboard.press("Control+z");
  assert.equal((await paragraphs())[2]!.bullet.kind, "char");
  await page.keyboard.press("Home");
  await page.keyboard.press("Tab");
  assert.equal((await paragraphs())[2]!.level, 1);
  await page.keyboard.press("Escape");
  await page.evaluate((cellId) => {
    window.playground.canvas.startEditing("table", undefined, cellId);
  }, table.cells[0]!.id);
  await page.keyboard.type("* ");
  const cdp = await page.context().newCDPSession(page);
  await cdp.send("Input.imeSetComposition", { text: "にほんご", selectionStart: 4, selectionEnd: 4 });
  await cdp.send("Input.insertText", { text: "日本語" });
  await page.waitForFunction(() => document.querySelector('[contenteditable="true"]')?.textContent?.includes("日本語"));
  await page.getByRole("button", { name: "箇条書きの階層を下げる", exact: true }).click();
  assert.equal(getTextBody(await state(), "table", table.cells[0]!.id).paragraphs[0]!.level, 1);
  await page.getByRole("button", { name: "箇条書きの階層を上げる", exact: true }).click();
  assert.equal(getTextBody(await state(), "table", table.cells[0]!.id).paragraphs[0]!.level, 0);
  await page.locator('.pg-canvas [contenteditable="true"]').focus();
  await page.keyboard.press("Tab");
  assert.equal(
    await page.locator('.pg-canvas [contenteditable="true"]').evaluate((el) => el.closest("[data-cell-id]")?.getAttribute("data-cell-id")),
    table.cells[1]!.id,
  );
  await page.keyboard.press("Shift+Tab");
  await page.keyboard.press("Enter");
  await page.keyboard.press("Enter");
  await page.keyboard.type("End");
  await page.keyboard.press("Escape");
  const result = await state();
  assert.deepEqual(
    getTextBody(result, "table", table.cells[0]!.id).paragraphs.map((p) => p.bullet.kind),
    ["char", "none"],
  );
  assert.equal(getTextBody(result, "table", table.cells[1]!.id).paragraphs[0]!.bullet.kind, "none");
  const saved = saveDocument(result, {});
  assert.deepEqual(loadDocument(saved).deck, result);
  const { data: parts } = exportPptxParts(result);
  const xml = String(parts.get("ppt/slides/slide1.xml"));
  assert.match(xml, /<a:buAutoNum[^>]+type="arabicPeriod"/);
  assert.match(xml, /<a:buChar[^>]+char="•"/);
  assert.match(xml, /<a:pPr[^>]+lvl="1"/);
  assert.match(xml, /日本語/);
  mkdirSync("out", { recursive: true });
  const pptx = exportPptx(result).data;
  const imported = importPptx(pptx).deck.slides[0]!.elements[0]!;
  assert.equal(imported.type, "shape");
  if (imported.type === "shape") {
    assert.deepEqual(
      imported.text!.paragraphs.map((p) => p.level),
      getTextBody(result, "t").paragraphs.map((p) => p.level),
    );
    assert.deepEqual(
      imported.text!.paragraphs.map((p) => p.marginLeft),
      getTextBody(result, "t").paragraphs.map((p) => p.marginLeft),
    );
  }
  writeFileSync("out/bullets.pptx", pptx);
  await page.screenshot({ path: "out/bullets.png" });
  assert.deepEqual(errors, []);
  console.log("箇条書き: 手入力・Tab階層変更・逆向き選択・連番・Undo/Redo・表セル移動・IME・保存・PPTXが成功");
});
