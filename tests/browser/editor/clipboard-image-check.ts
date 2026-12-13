import assert from "node:assert/strict";
import { mkdirSync, writeFileSync } from "node:fs";
import { unzipSync } from "fflate";
import { PNG } from "pngjs";
import { loadDocument } from "../../../packages/document/src/index.ts";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
} from "../../../packages/extension-office/src/model.ts";
import { exportPptx } from "../../../packages/extension-office/src/pptx.ts";
import { panelField } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ permissions: ["clipboard-read", "clipboard-write"] });

test("clipboard-image-check", async ({ context }) => {
  const png = new PNG({ width: 80, height: 40 });
  png.data.fill(255);
  const bytes = PNG.sync.write(png);
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [createTextBox("t", createFrame(0, 0, 4000000, 500000), createTextBody([createParagraph([createTextRun("本文")])]))]),
  );
  const url = serverURL("playground");

  const page = await context.newPage();
  const errors: string[] = [];
  page.on("pageerror", (error) => errors.push(error.message));
  await page.goto(url);
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  await page.evaluate(
    async (data) => {
      await navigator.clipboard.write([new ClipboardItem({ "image/png": new Blob([new Uint8Array(data)], { type: "image/png" }) })]);
    },
    [...bytes],
  );
  await (await panelField(page, "スライド編集領域")).focus();
  await page.keyboard.press("Control+v");
  await page.waitForFunction(() => window.playground.canvas.editor.deck.assets.length === 1);
  await page.evaluate(() => {
    const pg = window.playground;
    pg.canvas.undo();
    if (pg.canvas.editor.deck.assets.length !== 0) throw new Error("画像を1回でUndoできません");
    pg.canvas.redo();
    pg.canvas.startEditing("t");
  });
  await page.keyboard.press("Control+v");
  await page.waitForFunction(() => window.playground.canvas.editor.deck.assets.length === 2);
  const data = await page.evaluate(() => {
    const pg = window.playground;
    return Array.from(pg.save());
  });
  const saved = loadDocument(new Uint8Array(data));
  assert.equal(saved.deck.assets.length, 2);
  for (const asset of saved.deck.assets) {
    assert.equal(asset.pixelWidth, 80);
    assert.equal(asset.pixelHeight, 40);
  }
  const text = saved.deck.slides[0]!.elements[0]!;
  assert.ok(
    text.type === "shape" && text.text!.paragraphs[0]!.inlines[0]!.type === "text" && text.text!.paragraphs[0]!.inlines[0]!.text === "本文",
  );
  const pptx = exportPptx(saved.deck, { resolveAsset: (asset) => saved.images[asset.id]! }).data;
  assert.ok(Object.keys(unzipSync(pptx)).some((name) => name.startsWith("ppt/media/")));
  await page.evaluate(async (data) => window.playground.open(new Uint8Array(data)), data);
  await page.evaluate(async () => {
    const pg = window.playground;
    pg.canvas.startEditing("t");
    await navigator.clipboard.writeText("追加");
  });
  await page.keyboard.press("Control+v");
  await page.waitForFunction(() => document.querySelector('[contenteditable="true"]')?.textContent?.includes("追加"));

  for (const preserveView of [true, false]) {
    const result = await page.evaluate(
      async ({ data, deck, preserveView }) => {
        const pg = window.playground;
        pg.canvas.exitMode("text");
        pg.replaceDocument(deck, {});
        const file = new File([new Uint8Array(data)], "delayed.png", { type: "image/png" });
        let release!: (buffer: ArrayBuffer) => void;
        const delayed = new Promise<ArrayBuffer>((resolve) => {
          release = resolve;
        });
        Object.defineProperty(file, "arrayBuffer", { value: () => delayed });
        const pending = pg.canvas.images.insert(file).then(
          () => "ok",
          (error: Error) => error.message,
        );
        pg.replaceDocument(deck, {}, { preserveView });
        release(new Uint8Array(data).buffer);
        return { status: await pending, count: pg.canvas.editor.deck.assets.length };
      },
      { data: [...bytes], deck, preserveView },
    );
    assert.equal(result.status, preserveView ? "ok" : "読み込み中に文書が切り替わりました");
    assert.equal(result.count, preserveView ? 1 : 0);
  }
  await page.evaluate((deck) => {
    const pg = window.playground;
    pg.canvas.exitMode("text");
    pg.replaceDocument(deck, {});
    pg.canvas.select(["t"]);
    pg.canvas.focus();
  }, deck);
  await page.keyboard.press("Control+c");
  assert.equal(await page.evaluate(() => navigator.clipboard.readText()), "本文");
  const other = await context.newPage();
  await other.goto(url);
  await other.evaluate((deck) => {
    const pg = window.playground;
    pg.replaceDocument({ ...deck, slides: [{ ...deck.slides[0]!, elements: [] }] }, {});
    pg.canvas.focus();
  }, deck);
  await other.keyboard.press("Control+v");
  await other.waitForFunction(() => window.playground.canvas.editor.deck.slides[0]!.elements.length === 1);
  assert.equal(
    await other.evaluate(() => window.playground.canvas.editor.deck.slides[0]!.elements[0]!.frame.cx),
    4000000,
    "別ページでもHTML経由で内部構造を維持する",
  );
  await other.close();
  await page.bringToFront();
  const pngResult = await page.evaluate(async () => {
    const pg = window.playground;
    const before = pg.canvas.editor.version;
    await pg.canvas.clipboard.copyAsImage();
    const items = await navigator.clipboard.read();
    const image = await items[0]!.getType("image/png");
    return { bytes: [...new Uint8Array(await image.arrayBuffer())], unchanged: before === pg.canvas.editor.version };
  });
  const copiedPng = PNG.sync.read(Buffer.from(pngResult.bytes));
  assert.equal(copiedPng.width, 1280);
  assert.equal(copiedPng.height, 160);
  assert.equal(copiedPng.data[3], 0, "要素のPNGは透明背景");
  assert.ok(
    copiedPng.data.some((value, index) => index % 4 === 3 && value > 0),
    "透明な空画像にならない",
  );
  assert.ok(pngResult.unchanged);
  await page.evaluate(
    async (bytes) => {
      const pg = window.playground;
      await navigator.clipboard.write([new ClipboardItem({ "image/png": new Blob([new Uint8Array(bytes)], { type: "image/png" }) })]);
      pg.canvas.focus();
    },
    [...bytes],
  );
  await page.keyboard.press("Control+v");
  await page.waitForFunction(() => window.playground.canvas.editor.deck.slides[0]!.elements.at(-1)?.type === "image");
  const copiedImage = await page.evaluate(async () => {
    const pg = window.playground;
    pg.canvas.select([pg.canvas.editor.deck.slides[0]!.elements.at(-1)!.id]);
    await pg.canvas.clipboard.copyAsImage();
    const items = await navigator.clipboard.read();
    return [...new Uint8Array(await (await items[0]!.getType("image/png")).arrayBuffer())];
  });
  const pixels = PNG.sync.read(Buffer.from(copiedImage));
  assert.equal(pixels.width, 1280);
  assert.equal(pixels.height, 640);
  assert.deepEqual([...pixels.data.subarray(0, 4)], [255, 255, 255, 255], "選択画像のアセットを解決してコピーする");
  const copiedSlide = await page.evaluate(async () => {
    const pg = window.playground;
    pg.canvas.undo();
    await pg.canvas.clipboard.copyAsImage("slide");
    const items = await navigator.clipboard.read();
    return [...new Uint8Array(await (await items[0]!.getType("image/png")).arrayBuffer())];
  });
  const slidePng = PNG.sync.read(Buffer.from(copiedSlide));
  assert.equal(slidePng.width, 1280);
  assert.equal(slidePng.height, 720);
  assert.equal(slidePng.data[3], 255, "スライド全体は背景を含める");
  await page.evaluate(async () => {
    const pg = window.playground;
    await navigator.clipboard.write([
      new ClipboardItem({
        "text/html": new Blob(['<table><tr><td colspan="2"><b>表</b></td></tr><tr><td>A</td><td>B</td></tr></table>'], {
          type: "text/html",
        }),
        "text/plain": new Blob(["表\nA\tB"], { type: "text/plain" }),
      }),
    ]);
    pg.canvas.focus();
  });
  await page.keyboard.press("Control+v");
  await page.waitForFunction(() => window.playground.canvas.editor.deck.slides[0]!.elements.some((e) => e.type === "table"));
  const importedTable = await page.evaluate(() => window.playground.canvas.editor.deck.slides[0]!.elements.at(-1)!);
  assert.ok(
    importedTable.type === "table" &&
      importedTable.cells[0]!.columnSpan === 2 &&
      importedTable.cells[0]!.text.paragraphs[0]!.inlines[0]!.style.bold,
  );
  await page.evaluate(async () => {
    const pg = window.playground;
    pg.canvas.undo();
    pg.canvas.startEditing("t");
    await navigator.clipboard.write([
      new ClipboardItem({ "text/html": new Blob(['<b style="color:#123456">外部</b>'], { type: "text/html" }) }),
    ]);
  });
  await page.keyboard.press("Control+v");
  await page.waitForFunction(() =>
    window.playground.canvas.editor.deck.slides[0]!.elements.some(
      (e) =>
        e.type === "shape" &&
        e.text?.paragraphs.some((p) => p.inlines.some((i) => i.type === "text" && i.text.includes("外部") && i.style.bold)),
    ),
  );
  assert.deepEqual(errors, []);
  mkdirSync("out", { recursive: true });
  writeFileSync("out/clipboard-images.pptx", pptx);
  console.log(
    "画像貼り付け: 実クリップボード・文字編集中・Undo/Redo・保存再読込・PPTX・文字・HTML表・別ページ間の内部構造・PNGコピーが成功",
  );
});
