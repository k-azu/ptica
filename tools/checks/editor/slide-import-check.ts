import assert from "node:assert/strict";
import { mkdirSync, writeFileSync } from "node:fs";
import { loadDocument, saveDocument } from "../../../packages/extension-office/src/document.ts";
import {
  addSlide,
  createDeck,
  createEmptyDeck,
  createFrame,
  createImage,
  createParagraph,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  Editor,
} from "../../../packages/extension-office/src/model.ts";
import { exportPptx } from "../../../packages/extension-office/src/pptx.ts";
import { measurementFonts, serverURL, test } from "../../browser/fixtures.ts";

test.use({
  viewport: { width: 1600, height: 1100 },
  launchOptions: measurementFonts,
});

test("slide-import-check", async ({ context }) => {
  const png = Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg==", "base64");
  const source = createEmptyDeck();
  source.theme.name = "ブランドA";
  source.theme.colors.accent1 = "663399";
  source.assets.push({ id: "photo", kind: "image", uri: "asset:photo", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
  const editor = new Editor(source);
  const text = (id: string, value: string) =>
    createTextBox(
      id,
      createFrame(100000, 100000, 8000000, 1000000),
      createTextBody([
        createParagraph([
          createTextRun(value, { fonts: { latin: { kind: "theme", value: "major" }, eastAsian: { kind: "theme", value: "major" } } }),
        ]),
      ]),
    );
  for (const [index, id] of ["cover", "body", "image-layout"].entries()) {
    const elements = [text(`${id}.title`, id)];
    const slide = createSlide(id, elements);
    if (id === "body") slide.elements.push(createTable("body.table", createFrame(100000, 2000000, 8000000, 4000000), 3, 3));
    if (id === "image-layout") slide.elements.push(createImage("photo-image", "photo", createFrame(100000, 2000000, 4000000, 3000000)));
    assert.ok(editor.transact({ operations: [{ type: "insertSlide", index, slide }] }).ok);
  }
  const url = serverURL("playground");

  const page = await context.newPage();
  const errors: string[] = [];
  page.on("pageerror", (e) => errors.push(e.message));
  page.setDefaultTimeout(15000);
  await page.goto(url);
  const destination = new Editor(createDeck());
  destination.transact({ operations: addSlide(destination.deck, "existing1") });
  destination.transact({ operations: addSlide(destination.deck, "existing2") });
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), destination.deck);
  const read = () => page.evaluate(() => window.playground.canvas.editor.deck);
  const history = (action: "undo" | "redo") => page.evaluate((action) => window.playground.canvas[action](), action);
  const before = await read();
  const open = async () => {
    await page.locator('summary[aria-label="メインメニュー"]').click();
    assert.equal(await page.getByRole("button", { name: "テンプレート", exact: true }).count(), 0);
    await page.getByRole("button", { name: "別の資料からスライドを追加", exact: true }).click();
    return page.getByRole("dialog", { name: "別の資料からスライドを追加", exact: true });
  };
  let dialog = await open();
  const bytes = saveDocument(editor.deck, { photo: png });
  await dialog
    .locator('input[type="file"]')
    .setInputFiles({ name: "slides.cupptx", mimeType: "application/zip", buffer: Buffer.from(bytes) });
  await dialog.getByLabel("3枚目を選択", { exact: true }).check();
  await dialog.getByLabel("1枚目を選択", { exact: true }).check();
  assert.deepEqual(await read(), before, "読み込みと選択だけでは変更しない");
  assert.equal(await dialog.getByRole("button", { name: "現在のスライドの配色・フォントを適用", exact: true }).count(), 0);
  await dialog.locator(".cx-slide").first().waitFor();
  mkdirSync("out", { recursive: true });
  await page.screenshot({ path: "out/slide-import-dialog.png" });
  await dialog.getByRole("button", { name: "選択した2枚を追加", exact: true }).click();
  const inserted = await read();
  assert.equal(inserted.slides.length, 4);
  assert.equal(inserted.slides[0]!.id, "existing1");
  assert.equal(inserted.slides[3]!.id, "existing2");
  assert.ok(JSON.stringify(inserted.slides[1]).includes("cover"));
  assert.ok(JSON.stringify(inserted.slides[2]).includes("image-layout"));
  assert.deepEqual(inserted.theme, before.theme);
  assert.deepEqual(inserted.masters, before.masters);
  assert.deepEqual(inserted.masterLayouts, before.masterLayouts);
  assert.equal(inserted.assets.length, 1);
  await history("undo");
  assert.deepEqual(await read(), before, "複数ページを1回で取り消す");
  await history("redo");
  assert.deepEqual(await read(), inserted);
  const saved = await page.evaluate(() => Array.from(window.playground.save()));
  assert.deepEqual(loadDocument(new Uint8Array(saved)).deck, inserted);
  assert.deepEqual(Object.values(loadDocument(new Uint8Array(saved)).images)[0], new Uint8Array(png));
  await history("undo");
  dialog = await open();
  const mismatch = { ...editor.deck, slideSize: { ...editor.deck.slideSize, cx: editor.deck.slideSize.cx + 1 } };
  await dialog
    .locator('input[type="file"]')
    .setInputFiles({ name: "different.cupptx", mimeType: "application/zip", buffer: Buffer.from(saveDocument(mismatch, { photo: png })) });
  await dialog.getByRole("alert").filter({ hasText: "寸法" }).waitFor();
  assert.equal(await dialog.getByRole("button", { name: "選択したスライドを追加", exact: true }).isDisabled(), true);
  await dialog
    .locator('input[type="file"]')
    .setInputFiles({ name: "broken.cupptx", mimeType: "application/zip", buffer: Buffer.from("broken") });
  await dialog.getByRole("alert").waitFor();
  assert.deepEqual(await read(), before);
  await dialog
    .locator('input[type="file"]')
    .setInputFiles({ name: "slides.cupptx", mimeType: "application/zip", buffer: Buffer.from(bytes) });
  await dialog.getByLabel("3枚目を選択", { exact: true }).waitFor();
  await dialog.getByRole("button", { name: "すべて選択", exact: true }).click();
  await dialog.getByRole("button", { name: "選択を解除", exact: true }).click();
  assert.equal(await dialog.getByRole("button", { name: "選択したスライドを追加", exact: true }).isDisabled(), true);
  await dialog.getByRole("button", { name: "すべて選択", exact: true }).click();
  await dialog.getByRole("button", { name: "選択した3枚を追加", exact: true }).click();
  const all = await read();
  assert.equal(all.slides.length, 5);
  assert.ok(all.slides.flatMap((s) => s.elements).some((e) => e.type === "table"));
  mkdirSync("out", { recursive: true });
  writeFileSync("out/slide-import.pptx", exportPptx(all, { resolveAsset: () => png }).data);
  await page.screenshot({ path: "out/slide-import.png", fullPage: true });
  dialog = await open();
  await dialog.getByRole("button", { name: "キャンセル", exact: true }).click();
  assert.deepEqual(await read(), all);
  assert.deepEqual(errors, []);
  console.log("別資料から追加: サムネイル選択・一括追加・画像・表・配色維持・Undo/Redo・拒否条件・保存・PPTXが合格");
});
