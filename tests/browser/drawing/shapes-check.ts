import assert from "node:assert/strict";
import { mkdirSync, writeFileSync } from "node:fs";
import { createEmptyDeck, createSlide, type ShapeElement } from "../../../packages/extension-office/src/model.ts";
import { exportPptx } from "../../../packages/extension-office/src/pptx.ts";
import { panelField } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";
import { deck as shapes } from "../../visual/shapes-deck.ts";

test.use({ viewport: { width: 1400, height: 960 } });

test("shapes-check", async ({ context }) => {
  mkdirSync("out", { recursive: true });
  writeFileSync("out/preset-shapes.pptx", exportPptx(shapes).data);
  const url = serverURL("playground");

  const page = await context.newPage(),
    errors: string[] = [];
  page.on("pageerror", (e) => errors.push(e.message));
  page.setDefaultTimeout(10000);
  await page.goto(url);
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  const menu = page.locator('summary[aria-label="図形"]');
  await menu.click();
  assert.equal(await page.locator(".pg-shape-gallery button").count(), 188);
  assert.equal(await page.locator(".pg-shape-gallery select").count(), 0);
  await page.screenshot({ path: "out/shape-gallery.png" });
  await (await panelField(page, "図形を検索")).fill("右矢印");
  await page.getByRole("button", { name: "右矢印を挿入", exact: true }).click();
  const current = () => page.evaluate(() => window.playground.canvas.editor.drawingDeck());
  assert.equal(((await current()).slides[0]!.elements[0] as ShapeElement).geometry, "rightArrow");
  assert.equal(await page.locator("details.pg-menu[open]").count(), 0);
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.deepEqual(await current(), deck);
  await page.getByRole("button", { name: "やり直し", exact: true }).click();
  assert.equal((await current()).slides[0]!.elements.length, 1);
  await menu.click();
  await (await panelField(page, "図形を検索")).fill("cloud");
  await (await panelField(page, "図形を検索")).press("ArrowDown");
  assert.equal(await page.evaluate(() => document.activeElement?.getAttribute("aria-label")), "雲を挿入");
  await page.keyboard.press("Enter");
  assert.equal(((await current()).slides[0]!.elements.at(-1) as ShapeElement).geometry, "cloud");
  await page.evaluate(async () => {
    const ui = window.playground;
    await ui.open(ui.save());
  });
  assert.equal((await current()).slides[0]!.elements.length, 2);
  assert.deepEqual(errors, []);
  console.log("図形ギャラリー: 188種類・検索・即時挿入・キーボード・Undo/Redo・保存再読込が合格");
});
