import assert from "node:assert/strict";
import { mkdirSync, writeFileSync } from "node:fs";
import { createEmptyDeck, createFrame, createShape, createSlide } from "@ptica/extension-office/model";
import { PNG } from "pngjs";
import { clickEditorButton, openSlideImport, panelField, pressOnSlide } from "../../playwright/editor-controls.ts";
import { measurementFonts, serverURL, test } from "../../playwright/fixtures.ts";
import { preparePage } from "../../visual/browser.ts";

test.use({
  viewport: { width: 1800, height: 1200 },
  launchOptions: measurementFonts,
});

test("editing-check", async ({ context }) => {
  const url = serverURL("playground");

  const page = await context.newPage();
  await page.goto(url);
  await clickEditorButton(page, "スライドを追加");
  await page.locator('summary[aria-label="図形"]').click();
  await clickEditorButton(page, "四角形を挿入");
  await pressOnSlide(page, "Control+d");
  const snapshot = () =>
    page.evaluate(() => {
      const pg = window.playground;
      return {
        deck: pg.canvas.editor.deck,
        version: pg.canvas.editor.version,
        selection: pg.canvas.state.selection,
        slide: pg.canvas.editor.deck.slides[pg.canvas.state.slideIndex]!,
      };
    });
  const before = await snapshot();
  await (await panelField(page, "表示倍率")).selectOption("0.5");
  await page.evaluate(() => window.playground.canvas.select([]));
  const canvas = await page.locator(".pg-canvas").boundingBox();
  assert.ok(canvas);
  await page.mouse.move(canvas.x + 3, canvas.y + 3);
  await page.mouse.down();
  await page.mouse.move(canvas.x + canvas.width - 3, canvas.y + canvas.height - 3, { steps: 5 });
  await page.mouse.up();
  const selected = await snapshot();
  assert.deepEqual(
    selected.selection,
    before.slide.elements.map((e) => e.id),
  );
  assert.equal(selected.version, before.version);
  assert.deepEqual(selected.deck, before.deck);
  await page.mouse.move(canvas.x + 3, canvas.y + 3);
  await page.mouse.down();
  await page.mouse.move(canvas.x + 40, canvas.y + 40, { steps: 3 });
  await page.keyboard.press("Escape");
  await page.mouse.up();
  assert.deepEqual((await snapshot()).selection, selected.selection);
  await clickEditorButton(page, "グループ化");
  const grouped = await snapshot();
  const handle = page.locator('[data-handle="group:se"]');
  const bounds = await handle.boundingBox();
  assert.ok(bounds);
  await page.mouse.move(bounds.x + bounds.width / 2, bounds.y + bounds.height / 2);
  await page.mouse.down();
  await page.mouse.move(bounds.x + 50, bounds.y + 40, { steps: 5 });
  await page.mouse.up();
  const resized = await snapshot();
  assert.ok(resized.slide.elements[0]!.frame.cx > grouped.slide.elements[0]!.frame.cx);
  await clickEditorButton(page, "元に戻す");
  assert.deepEqual((await snapshot()).deck, grouped.deck);
  const child = await page.locator(".pg-canvas .cx-element[data-type='group'] .cx-element").first().boundingBox();
  assert.ok(child);
  await page.keyboard.down("Alt");
  // Clear of the area that a press on the corner handle reaches.
  await page.mouse.move(child.x + 30, child.y + 30);
  await page.mouse.down();
  await page.mouse.move(child.x + 50, child.y + 30, { steps: 3 });
  await page.mouse.up();
  await page.keyboard.up("Alt");
  assert.equal(
    (await snapshot()).slide.elements[0]!.frame.x - grouped.slide.elements[0]!.frame.x,
    Math.round((20 * grouped.deck.slideSize.cx) / (960 * 0.5)),
  );
  await clickEditorButton(page, "元に戻す");
  assert.deepEqual((await snapshot()).deck, grouped.deck);
  await (await panelField(page, "表示倍率")).selectOption("fit");
  await page.setViewportSize({ width: 1200, height: 900 });
  // The editor fits the canvas to the new size from a ResizeObserver, which gives the test nothing to wait on.
  await page.waitForTimeout(100);
  const fitted = await page.locator(".pg-canvas").boundingBox(),
    stage = await page.locator(".pg-stage").boundingBox();
  assert.ok(fitted && stage);
  assert.ok(fitted.width <= stage.width && fitted.height <= stage.height);
  await page.setViewportSize({ width: 1800, height: 1200 });
  await (await panelField(page, "表示倍率")).selectOption("1");
  await clickEditorButton(page, "テキストを挿入");
  const rendered = await page.evaluate(async () => {
    const pg = window.playground;
    return {
      png: Array.from(await pg.canvas.output.renderSlidePng(undefined, 960)),
      report: await pg.canvas.output.inspectSlide(),
      version: pg.canvas.editor.version,
    };
  });
  assert.deepEqual(rendered.png.slice(0, 8), [137, 80, 78, 71, 13, 10, 26, 10]);
  const actual = PNG.sync.read(Buffer.from(rendered.png)),
    reference = PNG.sync.read(await page.locator(".pg-canvas .cx-slide").screenshot());
  assert.equal(actual.width, reference.width);
  assert.equal(actual.height, reference.height);
  let changed = 0;
  for (let i = 0; i < actual.data.length; i += 4)
    if (
      Math.abs(actual.data[i]! - reference.data[i]!) +
        Math.abs(actual.data[i + 1]! - reference.data[i + 1]!) +
        Math.abs(actual.data[i + 2]! - reference.data[i + 2]!) >
      30
    )
      changed++;
  assert.ok(changed / (actual.width * actual.height) < 0.02, `PNGと画面の差: ${changed}`);
  assert.equal(rendered.report.version, rendered.version);
  assert.equal(rendered.report.textMeasured, true);
  const assetCount = (await snapshot()).deck.assets.length;
  const chooser = page.waitForEvent("filechooser");
  await clickEditorButton(page, "画像を挿入");
  await (await chooser).setFiles({
    name: "test.png",
    mimeType: "image/png",
    buffer: Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg==", "base64"),
  });
  await page.waitForFunction((count) => window.playground.canvas.editor.deck.assets.length > count, assetCount);
  const sourceTemplate = await snapshot();
  await page
    .evaluate(() => {
      const pg = window.playground;
      // 通常の文書保存・読み込みと同じ画像実体を使う。
      return Array.from(pg.save());
    })
    .then(async (bytes) => {
      await openSlideImport(page);
      const dialog = page.getByRole("dialog", { name: "別の文書からスライドを追加", exact: true });
      await dialog
        .locator('input[type="file"]')
        .setInputFiles({ name: "source.ptica", mimeType: "application/zip", buffer: Buffer.from(bytes) });
      const sourceIndex = sourceTemplate.deck.slides.findIndex((s) => s.id === sourceTemplate.slide.id);
      await dialog.getByLabel(`${sourceIndex + 1}枚目を選択`, { exact: true }).check();
      await dialog.getByRole("button", { name: "選択した1枚を追加", exact: true }).click();
    });
  const reused = await snapshot();
  assert.equal(reused.deck.slides.length, sourceTemplate.deck.slides.length + 1);
  assert.equal(reused.deck.assets.length, sourceTemplate.deck.assets.length + 1);
  assert.equal(reused.slide.elements.length, sourceTemplate.slide.elements.length);
  await clickEditorButton(page, "元に戻す");
  assert.deepEqual((await snapshot()).deck, sourceTemplate.deck);
  const exported = await page.evaluate(async () => {
    const pg = window.playground;
    return {
      pdf: Array.from(await pg.canvas.output.exportPdf(640)),
      png: Array.from(await pg.canvas.output.renderSlidePng(undefined, 640)),
      count: pg.canvas.editor.deck.slides.length,
    };
  });
  mkdirSync("out", { recursive: true });
  writeFileSync("out/authoring-next.pdf", new Uint8Array(exported.pdf));
  const reader = await context.newPage();
  await preparePage(reader, 640);
  try {
    const pages = await reader.evaluate((data) => window.ptica.renderPdf(data, 640), exported.pdf);
    assert.equal(pages.length, exported.count);
    const png = PNG.sync.read(Buffer.from(exported.png)),
      pdfImage = PNG.sync.read(Buffer.from(pages.at(-1)!.png.split(",")[1]!, "base64"));
    assert.equal(png.width, pdfImage.width);
    assert.equal(png.height, pdfImage.height);
    let error = 0;
    for (let i = 0; i < png.data.length; i++) error += Math.abs(png.data[i]! - pdfImage.data[i]!);
    assert.ok(error / png.data.length < 0.1, `PDF画像の差: ${error / png.data.length}`);
  } finally {
    await reader.close();
  }
  const snapDeck = createEmptyDeck();
  const unit = 12700;
  snapDeck.slides = [
    createSlide("snap", [
      createShape("resize", "rect", createFrame(100 * unit, 100 * unit, 100 * unit, 100 * unit)),
      createShape("target", "rect", createFrame(400 * unit, 400 * unit, 100 * unit, 100 * unit)),
    ]),
  ];
  await page.evaluate((deck) => {
    const pg = window.playground;
    pg.replaceDocument(deck, {});
    pg.canvas.select(["resize"]);
  }, snapDeck);
  const shape = page.locator('.pg-canvas .cx-element[data-element-id="resize"]');
  for (const zoom of [0.5, 1, 2]) {
    await page.evaluate((z) => window.playground.canvas.view.setZoom(z), zoom);
    const corner = page.locator('[data-handle="shape:e"]');
    await corner.scrollIntoViewIfNeeded();
    const box = (await corner.boundingBox())!;
    // ハンドルの中心以外をつかんでも、吸着はポインターではなく図形の辺を基準にする。
    const start = { x: box.x + box.width / 2 + 2, y: box.y + box.height / 2 };
    const end = { x: start.x + 200 * zoom - 4, y: start.y };
    const original = (await snapshot()).deck;
    await page.mouse.move(start.x, start.y);
    await page.mouse.down();
    await page.mouse.move(end.x, end.y, { steps: 4 });
    assert.deepEqual((await snapshot()).deck, original, "プレビューで文書を変更しない");
    assert.equal(await shape.evaluate((el) => (el as HTMLElement).style.width), "300px");
    const guide = page.locator(".pg-guide");
    assert.equal(await guide.count(), 1);
    assert.equal(await guide.evaluate((el) => (el as HTMLElement).style.left), "400px");
    const line = (await guide.boundingBox())!,
      snapped = (await corner.boundingBox())!;
    assert.ok(Math.abs(line.x - (snapped.x + snapped.width / 2)) < 1, "実画面でハンドルとガイドが一致する");
    await page.keyboard.down("Alt");
    assert.equal(await guide.count(), 0);
    assert.equal(await shape.evaluate((el) => (el as HTMLElement).style.width), `${300 - 4 / zoom}px`);
    await page.keyboard.up("Alt");
    assert.equal(await guide.count(), 1);
    assert.equal(await shape.evaluate((el) => (el as HTMLElement).style.width), "300px");
    await page.mouse.up();
    const committed = (await snapshot()).deck;
    assert.equal(committed.slides[0]!.elements[0]!.frame.cx, 300 * unit);
    assert.equal(await guide.count(), 0);
    await page.evaluate(() => window.playground.canvas.undo());
    assert.deepEqual((await snapshot()).deck, original);
    await page.evaluate(() => window.playground.canvas.redo());
    assert.deepEqual((await snapshot()).deck, committed);
    await page.evaluate(() => window.playground.canvas.undo());
  }
  console.log("リサイズのスナップ・ガイド・Alt切替・倍率・Undo/Redo: 合格");
  console.log("PDFのページ数・画像・保存: 合格");
  console.log("画像を含むスライドの保存・別資料から追加・Undo: 合格");
  console.log("PNG描画と品質診断: 合格");
  console.log("ズーム・範囲選択・グループの拡大縮小・Undo: 合格");
});
