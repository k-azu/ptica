import assert from "node:assert/strict";
import { mkdirSync, writeFileSync } from "node:fs";
import { createEmptyDeck, createSlide, type ShapeElement } from "@ptica/extension-office/model";
import { expect } from "playwright/test";
import { exportPptx } from "../../fixtures/office-sdk.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";
import { deck as shapes } from "../../visual/shapes-deck.ts";

test.use({ viewport: { width: 1400, height: 960 } });

test("shapes-check", async ({ context }) => {
  mkdirSync("out", { recursive: true });
  writeFileSync("out/preset-shapes.pptx", (await exportPptx(shapes)).data);
  const url = serverURL("playground");

  const page = await context.newPage(),
    errors: string[] = [];
  page.on("pageerror", (e) => errors.push(e.message));
  page.setDefaultTimeout(10000);
  await page.goto(url);
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  const menu = page.getByRole("button", { name: "図形を挿入", exact: true });
  await menu.click();
  assert.equal(await page.locator(".pg-shape-gallery button").count(), 179);
  // The list fits the window, whatever its height, and scrolls.
  for (const height of [960, 420]) {
    await page.setViewportSize({ width: 1400, height });
    // The page hears of its new size only in the next frame.
    await expect(async () => {
      const list = (await page.locator(".pg-shape-popover").boundingBox())!;
      const dock = (await page.locator(".pg-toolbar").boundingBox())!;
      assert.ok(list.y >= 0 && list.y + list.height <= dock.y, `${height}: ${JSON.stringify(list)}`);
    }).toPass({ timeout: 2000 });
    assert.ok(await page.locator(".pg-shape-gallery").evaluate((node) => node.scrollHeight > node.clientHeight));
  }
  await page.setViewportSize({ width: 1400, height: 960 });
  await page.screenshot({ path: "out/shape-gallery.png" });
  await page.getByLabel("図形を検索", { exact: true }).fill("右矢印");
  await page.getByRole("button", { name: "右矢印を挿入", exact: true }).click();
  await page.keyboard.press("Enter");
  const current = () => page.evaluate(() => window.playground.canvas.editor.drawingDeck());
  assert.equal(((await current()).slides[0]!.elements[0] as ShapeElement).geometry, "rightArrow");
  assert.equal(await page.locator(".pg-shape-popover").count(), 0);
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.deepEqual(await current(), deck);
  await page.getByRole("button", { name: "やり直す", exact: true }).click();
  assert.equal((await current()).slides[0]!.elements.length, 1);
  await menu.click();
  assert.equal(await page.getByLabel("図形を検索", { exact: true }).inputValue(), "", "the search is empty again");
  assert.equal(await page.locator(".pg-shape-gallery button").first().getAttribute("title"), "右矢印");
  await page.getByLabel("図形を検索", { exact: true }).fill("cloud");
  await page.getByLabel("図形を検索", { exact: true }).press("ArrowDown");
  assert.equal(await page.evaluate(() => document.activeElement?.getAttribute("aria-label")), "雲を挿入");
  await page.keyboard.press("Enter");
  assert.equal((await current()).slides[0]!.elements.length, 1, "Enter in the list only takes the shape");
  await page.keyboard.press("Enter");
  assert.equal(((await current()).slides[0]!.elements.at(-1) as ShapeElement).geometry, "cloud");
  await page.evaluate(async () => {
    const ui = window.playground;
    await ui.open(ui.save());
  });
  assert.equal((await current()).slides[0]!.elements.length, 2);
  assert.deepEqual(errors, []);
  console.log("Shape gallery: every shape, search, recent shapes, keyboard, undo and redo, and saving passed");
});
