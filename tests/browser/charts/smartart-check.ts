import assert from "node:assert/strict";
import { mkdirSync, writeFileSync } from "node:fs";
import { getTextBody } from "@ptica/extension-office/app-api";
import type { Deck, GroupElement } from "@ptica/extension-office/model";
import { readSmartArt } from "@ptica/extension-smartart";
import type { renderSlidePng } from "@ptica/renderer/adapter";
import { build } from "esbuild";
import { expect } from "playwright/test";
import { PNG } from "pngjs";
import { smartArtDeck } from "../../../packages/ooxml/examples/smartart-deck.ts";
import { exportPptx, importPptx, loadDocument, officeSdk } from "../../fixtures/office-sdk.ts";
import { revealEditorControl, setColorCode, setEditorProperty } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1600, height: 1100 } });
test("smartart-check", async ({ page }) => {
  const errors: string[] = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.goto(serverURL("playground"));
  await page.waitForFunction(() => !!window.playground);
  const bundle = await build({
    stdin: {
      contents:
        'import { renderSlidePng } from "@ptica/renderer/adapter"; import { officeRenderOptions } from "./tests/fixtures/office-render-options.ts"; window.artPng = (deck, id, options) => renderSlidePng(deck, id, officeRenderOptions(options));',
      resolveDir: process.cwd(),
    },
    bundle: true,
    write: false,
    format: "iife",
    platform: "browser",
  });
  await page.addScriptTag({ content: bundle.outputFiles[0]!.text });
  const deck = smartArtDeck();
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  await page.evaluate(() => window.playground.canvas.select(["diagram"]));
  const state = () => page.evaluate(() => window.playground.canvas.editor.deck);
  const group = (deck: Deck) => deck.slides[0]!.elements[0] as GroupElement;
  const count = async () => readSmartArt(group(await state()))!.nodes.length;
  const click = async (name: string) => {
    await (await revealEditorControl(page, page.getByRole("button", { name, exact: true }))).click();
    await page.evaluate(() => new Promise<void>((resolve) => requestAnimationFrame(() => requestAnimationFrame(() => resolve()))));
  };
  // The person writes an item and goes on with the next one.
  await (await revealEditorControl(page, page.getByLabel("SmartArtの項目1", { exact: true }))).fill("企画");
  await click("項目を足す");
  assert.equal(await count(), 2);
  await expect(page.getByLabel("SmartArtの項目1", { exact: true })).toHaveValue("企画");
  await expect(page.getByLabel("SmartArtの項目2", { exact: true })).toBeFocused();
  const two = await state();
  await (await revealEditorControl(page, page.getByRole("button", { name: "項目2を上へ", exact: true }))).focus();
  await page.keyboard.press("Enter");
  await expect(page.getByLabel("SmartArtの項目1", { exact: true })).toBeFocused();
  let changed = await state();
  assert.equal(readSmartArt(group(changed))!.nodes[0]!.modelId, readSmartArt(group(two))!.nodes[1]!.modelId);
  await setEditorProperty(page, "SmartArtの項目1", "企画・営業");
  // Leaving the field applies the text to its data point.
  changed = await state();
  assert.equal(getTextBody(changed, readSmartArt(group(changed))!.nodes[0]!.textId).paragraphs[0]!.inlines[0]!.type, "text");
  assert.ok(JSON.stringify(getTextBody(changed, readSmartArt(group(changed))!.nodes[0]!.textId)).includes("企画・営業"));
  await click("項目2を削除");
  assert.equal(await count(), 1);
  await expect(page.getByLabel("SmartArtの項目1", { exact: true })).toBeFocused();
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.deepEqual(await state(), changed);
  // The panel of the shape and that of its text change the format of an item, and the path goes back to the list.
  const first = readSmartArt(group(changed))!.nodes[0]!;
  await click("項目1の図形の書式");
  await expect(page.locator(".pg-inspector").getByLabel("塗りの色", { exact: true })).toBeFocused();
  await setColorCode(page, "塗りの色", "#336699");
  const toList = () => page.locator(".pg-scope-bar").getByRole("button", { name: "SmartArt", exact: true }).click();
  await toList();
  await expect(page.getByLabel("SmartArtの項目1", { exact: true })).toBeVisible();
  await click("項目1の文字の書式");
  await expect(page.getByLabel("フォント", { exact: true })).toBeFocused();
  await setEditorProperty(page, "文字の大きさ(pt)", "20");
  // The box of the text cannot keep a fill in the exported file, and the layout places the items.
  for (const section of ["fill", "arrange"]) assert.equal(await page.locator(`.pg-inspector [data-section="${section}"]`).count(), 0);
  changed = await state();
  assert.equal(getTextBody(changed, first.textId).paragraphs[0]!.inlines[0]!.style.size, 2000);
  assert.ok(JSON.stringify(group(changed).children.find((el) => el.id === first.shapeId)).includes("336699"));
  assert.equal(readSmartArt(group(changed))!.nodes.length, 2);
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.notEqual(getTextBody(await state(), first.textId).paragraphs[0]!.inlines[0]!.style.size, 2000);
  await page.getByRole("button", { name: "やり直す", exact: true }).click();
  assert.deepEqual(await state(), changed);
  await toList();
  const output = await exportPptx(changed),
    back = importPptx(output.data);
  assert.equal(readSmartArt(group(back.deck))!.nodes.length, 2);
  assert.deepEqual(back.diagnostics, []);
  assert.deepEqual(loadDocument(officeSdk.saveDocument(changed, {})).deck, changed);
  const pixels = async (model: Deck) =>
    PNG.sync.read(
      Buffer.from(
        await page.evaluate(
          async (deck) =>
            Array.from(await (window as unknown as { artPng: typeof renderSlidePng }).artPng(deck, deck.slides[0]!.id, { width: 800 })),
          model,
        ),
      ),
    );
  assert.ok(
    (await pixels(changed)).data.equals((await pixels(back.deck)).data),
    "the exported file draws the circles, the text and the insets the same",
  );
  mkdirSync("out", { recursive: true });
  writeFileSync("out/smartart-native.pptx", output.data);
  assert.deepEqual(errors, []);
});
