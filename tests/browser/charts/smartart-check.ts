import assert from "node:assert/strict";
import { mkdirSync, writeFileSync } from "node:fs";
import { readSmartArt } from "@ptica/extension-smartart";
import { build } from "esbuild";
import { expect } from "playwright/test";
import { PNG } from "pngjs";
import { getTextBody } from "../../../packages/extension-office/src/app-api.ts";
import type { Deck, GroupElement } from "../../../packages/extension-office/src/model.ts";
import { smartArtDeck } from "../../../packages/ooxml/examples/smartart-deck.ts";
import type { renderSlidePng } from "../../../packages/renderer/src/adapter.ts";
import { exportPptx, importPptx, loadDocument, officeSdk } from "../../fixtures/office-sdk.ts";
import { revealEditorControl, setEditorProperty } from "../../playwright/editor-controls.ts";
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
        'import { renderSlidePng } from "./packages/renderer/src/adapter.ts"; import { officeRenderOptions } from "./tests/fixtures/office-render-options.ts"; window.artPng = (deck, id, options) => renderSlidePng(deck, id, officeRenderOptions(options));',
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
  await click("SmartArtの項目を追加");
  assert.equal(await count(), 2);
  await expect(page.getByLabel("SmartArtの項目2", { exact: true })).toBeFocused();
  const two = await state();
  await (await revealEditorControl(page, page.getByRole("button", { name: "項目2を上へ", exact: true }))).focus();
  await page.keyboard.press("Enter");
  await expect(page.getByLabel("SmartArtの項目1", { exact: true })).toBeFocused();
  let changed = await state();
  assert.equal(readSmartArt(group(changed))!.nodes[0]!.modelId, readSmartArt(group(two))!.nodes[1]!.modelId);
  await setEditorProperty(page, "SmartArtの項目1", "企画・営業");
  // textareaはTabを入力に使わないため、変更確定後にデータ点の本文が更新される。
  changed = await state();
  assert.equal(getTextBody(changed, readSmartArt(group(changed))!.nodes[0]!.textId).paragraphs[0]!.inlines[0]!.type, "text");
  assert.ok(JSON.stringify(getTextBody(changed, readSmartArt(group(changed))!.nodes[0]!.textId)).includes("企画・営業"));
  await click("項目2を削除");
  assert.equal(await count(), 1);
  await expect(page.getByLabel("SmartArtの項目1", { exact: true })).toBeFocused();
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.deepEqual(await state(), changed);
  // 項目を解除せず、通常の書式パネルで図形色と文字サイズを編集し、項目一覧へ戻れる。
  const first = readSmartArt(group(changed))!.nodes[0]!;
  await click("項目1の図形の書式");
  await expect(page.getByLabel("塗りの種類", { exact: true })).toBeFocused();
  await setEditorProperty(page, "図形の塗り", "#336699");
  await click("SmartArtの項目に戻る");
  await expect(page.getByRole("tab", { name: "データ", exact: true })).toBeFocused();
  await page.keyboard.press("Tab");
  await expect(page.getByLabel("SmartArtの項目1", { exact: true })).toBeFocused();
  await click("項目1の文字の書式");
  await expect(page.getByLabel("日本語フォント", { exact: true })).toBeFocused();
  await setEditorProperty(page, "文字サイズ(pt)", "20");
  assert.equal(
    await page.getByRole("tab", { name: "スタイル", exact: true }).count(),
    0,
    "本文用の図形には出力で保持できない塗りの操作を出さない",
  );
  assert.equal(await page.getByRole("tab", { name: "配置", exact: true }).count(), 0, "項目の配置はSmartArtの自動配置に従う");
  changed = await state();
  assert.equal(getTextBody(changed, first.textId).paragraphs[0]!.inlines[0]!.style.size, 2000);
  assert.ok(JSON.stringify(group(changed).children.find((el) => el.id === first.shapeId)).includes("336699"));
  assert.equal(readSmartArt(group(changed))!.nodes.length, 2);
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.notEqual(getTextBody(await state(), first.textId).paragraphs[0]!.inlines[0]!.style.size, 2000);
  await page.getByRole("button", { name: "やり直し", exact: true }).click();
  assert.deepEqual(await state(), changed);
  await click("SmartArtの項目に戻る");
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
  assert.ok((await pixels(changed)).data.equals((await pixels(back.deck)).data), "ネイティブ出力後も円・本文・余白の画素を保持する");
  mkdirSync("out", { recursive: true });
  writeFileSync("out/smartart-native.pptx", output.data);
  assert.deepEqual(errors, []);
});
