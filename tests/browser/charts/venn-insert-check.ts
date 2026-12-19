import assert from "node:assert/strict";
import { mkdirSync, writeFileSync } from "node:fs";
import { readSmartArt, VENN_LAYOUT_ID } from "@ptica/extension-smartart";
import { getTextBody } from "../../../packages/extension-office/src/app-api.ts";
import { createEmptyDeck, type GroupElement, validateDeck } from "../../../packages/extension-office/src/model.ts";
import { exportPptx, importPptx, loadDocument, officeSdk } from "../../fixtures/office-sdk.ts";

import { clickEditorButton, revealEditorControl, setEditorProperty } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1500, height: 1100 } });
test("venn-insert-check", async ({ page }) => {
  const errors: string[] = [];
  page.on("pageerror", (error) => errors.push(error.message));
  await page.goto(serverURL("playground"));
  await page.waitForFunction(() => !!window.playground);
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), createEmptyDeck());
  const state = () => page.evaluate(() => window.playground.canvas.editor.deck);
  const empty = await state();
  await clickEditorButton(page, "SmartArtのベン図を挿入");
  let made = await state(),
    group = made.slides[0]!.elements[0] as GroupElement;
  assert.equal(readSmartArt(group)!.layoutId, VENN_LAYOUT_ID);
  assert.equal(readSmartArt(group)!.nodes.length, 3);
  assert.deepEqual(validateDeck(made), []);
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.deepEqual(await state(), empty, "空の文書への挿入はスライドと一緒に戻せる");
  await page.getByRole("button", { name: "やり直し", exact: true }).click();
  assert.deepEqual(await state(), made);
  await page.evaluate((id) => window.playground.canvas.select([id]), group.id);
  await setEditorProperty(page, "SmartArtの項目1", "企画\n営業");
  const click = async (name: string) => {
    await (await revealEditorControl(page, page.getByRole("button", { name, exact: true }))).click();
  };
  await click("SmartArtの項目を追加");
  group = (await state()).slides[0]!.elements[0] as GroupElement;
  assert.equal(readSmartArt(group)!.nodes.length, 4);
  await click("項目4を上へ");
  await click("項目2を削除");
  await click("項目1の図形の書式");
  await setEditorProperty(page, "図形の塗り", "#336699");
  await click("SmartArtの項目に戻る");
  await click("項目1の文字の書式");
  await setEditorProperty(page, "文字サイズ(pt)", "22");
  made = await state();
  group = made.slides[0]!.elements[0] as GroupElement;
  assert.equal(readSmartArt(group)!.nodes.length, 3);
  assert.equal(getTextBody(made, readSmartArt(group)!.nodes[0]!.textId).paragraphs[0]!.inlines[0]!.style.size, 2200);
  assert.deepEqual(loadDocument(officeSdk.saveDocument(made, {})).deck, made);
  const output = await exportPptx(made),
    back = importPptx(output.data);
  assert.deepEqual(back.diagnostics, []);
  const restored = back.deck.slides[0]!.elements[0] as GroupElement;
  assert.equal(readSmartArt(restored)!.nodes.length, 3);
  assert.equal(getTextBody(back.deck, readSmartArt(restored)!.nodes[0]!.textId).paragraphs[0]!.inlines[0]!.style.size, 2200);
  assert.ok(JSON.stringify(restored.children[0]).includes("336699"));
  assert.ok(JSON.stringify(getTextBody(back.deck, readSmartArt(restored)!.nodes[0]!.textId)).includes("企画"));
  mkdirSync("out", { recursive: true });
  writeFileSync("out/venn-created.pptx", output.data);
  assert.deepEqual(errors, []);
});
