import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { strFromU8, unzipSync } from "fflate";
import {
  chooseOfferedFont,
  chooseSlideAction,
  clickEditorButton,
  insertWithTool,
  panelField,
  pressOnSlide,
} from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1800, height: 1300 } });

test("object-check", async ({ context }) => {
  const url = serverURL("playground");

  const page = await context.newPage();
  page.setDefaultTimeout(15000);
  await page.goto(url);
  const deck = () => page.evaluate(() => window.playground.canvas.editor.deck);
  const click = (name: string) => clickEditorButton(page, name);
  const original = (await deck()).slides.length;
  await click("スライドを追加");
  assert.equal((await deck()).slides.length, original + 1);
  await insertWithTool(page, "テキスト");
  const id = await page.evaluate(() => window.playground.canvas.state.selection[0]!);
  await page.locator(`.pg-canvas .cx-element[data-element-id="${id}"]`).dblclick();
  await page.keyboard.insertText("新しい本文");
  await page.keyboard.press("Control+a");
  await chooseOfferedFont(await panelField(page, "フォント"));
  await page.keyboard.press("Escape");
  await insertWithTool(page, "図形", "楕円");
  const shape = () =>
    page.evaluate(() => {
      const pg = window.playground;
      return pg.canvas.editor.deck.slides[pg.canvas.state.slideIndex]!.elements.find((e) => e.id === pg.canvas.state.selection[0])!;
    });
  const before = await shape();
  const drag = async (name: string, dx: number, dy: number) => {
    const node = page.getByRole("button", { name, exact: true });
    await node.scrollIntoViewIfNeeded();
    const b = (await node.boundingBox())!;
    await page.mouse.move(b.x + b.width / 2, b.y + b.height / 2);
    await page.mouse.down();
    await page.mouse.move(b.x + b.width / 2 + dx, b.y + b.height / 2 + dy, { steps: 5 });
    await page.mouse.up();
  };
  await drag("図形の右下を拡大縮小", 30, 20);
  assert.ok((await shape()).frame.cx > before.frame.cx);
  await click("元に戻す");
  assert.deepEqual(await shape(), before);
  await drag("要素を回転", 60, 30);
  assert.notEqual((await shape()).frame.rot, 0);
  await pressOnSlide(page, "Control+d");
  assert.notEqual((await shape()).id, before.id);
  const copied = (await shape()).id;
  await click("最背面へ");
  assert.equal((await deck()).slides[1]!.elements[0]!.id, copied);
  await chooseSlideAction(page, "スライドを複製");
  assert.equal((await deck()).slides.length, original + 2);
  await chooseSlideAction(page, "スライドを前へ");
  await chooseSlideAction(page, "スライドを後へ");
  const saved = await page.evaluate(() => Array.from(window.playground.save()));
  const beforeOpen = await deck();
  await page.evaluate(async (bytes) => {
    await window.playground.open(new Uint8Array(bytes));
  }, saved);
  assert.deepEqual(await deck(), beforeOpen);
  const download = page.waitForEvent("download");
  await click("PowerPoint（.pptx）");
  const parts = unzipSync(readFileSync((await (await download).path())!));
  assert.ok(
    Object.entries(parts).some(
      ([name, bytes]) => name.startsWith("ppt/slides/slide") && name.endsWith(".xml") && strFromU8(bytes).includes("新しい本文"),
    ),
  );
  await chooseSlideAction(page, "スライドを削除");
  assert.equal((await deck()).slides.length, original + 1);
  await click("元に戻す");
  assert.deepEqual(await deck(), beforeOpen);
  console.log("基本編集: スライド・文字・図形の挿入/変形/複製/重なり順・保存・PPTX・Undoが合格");
});
