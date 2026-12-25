import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import type { ImageElement } from "@ptica/extension-office/model";
import { unzipSync } from "fflate";
import { expect } from "playwright/test";
import { PNG } from "pngjs";
import { clickEditorButton, insertImageFile, panelField, setEditorProperty } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1700, height: 1100 } });

test("media-check", async ({ context }) => {
  // 画像ファイルの挿入から、Undo/Redo、PPTXへの埋め込みまでを実ブラウザで確かめる。

  const png = new PNG({ width: 80, height: 40 });
  png.data.fill(255);
  const bytes = PNG.sync.write(png);
  const url = serverURL("playground");

  const page = await context.newPage();
  page.setDefaultTimeout(15000);
  await page.goto(url);
  await insertImageFile(page, { name: "image.png", mimeType: "image/png", buffer: bytes });
  await page.waitForFunction(() => {
    const pg = window.playground;
    return pg.canvas.editor.deck.assets.some((a) => a.uri.startsWith("asset:"));
  });
  const result = await page.evaluate(async () => {
    const pg = window.playground;
    const id = pg.canvas.state.selection[0]!;
    const element = () => pg.canvas.editor.deck.slides[pg.canvas.state.slideIndex]!.elements.find((el) => el.id === id)!;
    const frame = element().frame;
    const assetCount = pg.canvas.editor.deck.assets.length;
    pg.canvas.undo();
    const undone = !element() && pg.canvas.editor.deck.assets.length === assetCount - 1;
    pg.canvas.redo();
    const restored = element().frame;
    pg.canvas.images.setLayout(id, 3600000, { left: 25000, right: 0, top: 0, bottom: 0 });
    const cropped = element().frame;
    const version = pg.canvas.editor.version;
    let invalid = false;
    try {
      await pg.canvas.images.insert(new File(["bad"], "bad.png", { type: "image/png" }));
    } catch {
      invalid = true;
    }
    pg.canvas.select([id]);
    return { frame, undone, restored, cropped, invalid: invalid && pg.canvas.editor.version === version };
  });
  assert.equal(result.frame.cx / result.frame.cy, 2);
  assert.ok(result.undone && result.invalid);
  assert.deepEqual(result.frame, result.restored);
  assert.equal(result.cropped.cx, 3600000);
  assert.equal(result.cropped.cy, 2400000);
  const state = () =>
    page.evaluate(() => {
      const pg = window.playground;
      return pg.canvas.editor.deck.slides[pg.canvas.state.slideIndex]!.elements.find(
        (el) => el.id === pg.canvas.state.selection[0],
      ) as ImageElement;
    });
  const beforeProperties = await state();
  await (await panelField(page, "横幅(cm)")).fill("8");
  await (await panelField(page, "横幅(cm)")).press("Enter");
  assert.equal((await state()).frame.cx, 2880000, "Enter applies the width of the image");
  await clickEditorButton(page, "元に戻す");
  assert.deepEqual(await state(), beforeProperties);
  // The numbers of the four sides are in the panel while the person crops.
  await clickEditorButton(page, "切り抜き");
  await setEditorProperty(page, "左の切り抜き(%)", "20");
  assert.equal((await state()).crop.left, 20000);
  await clickEditorButton(page, "元に戻す");
  await clickEditorButton(page, "切り抜きを完了");
  assert.deepEqual(await state(), beforeProperties);
  const dragHandle = async (label: string, dx: number, dy: number, cancel = false) => {
    const node = page.getByRole("button", { name: label, exact: true });
    await node.scrollIntoViewIfNeeded();
    const box = (await node.boundingBox())!;
    await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2);
    await page.mouse.down();
    await page.mouse.move(box.x + box.width / 2 + dx, box.y + box.height / 2 + dy, { steps: 5 });
    if (cancel) await page.keyboard.press("Escape");
    await page.mouse.up();
  };
  let image = await state();
  await dragHandle("画像の右下を拡大縮小", 45, 30, true);
  assert.deepEqual(await state(), image, "Escapeで操作を取り消す");
  await dragHandle("画像の右下を拡大縮小", 45, 30);
  let resized = await state();
  assert.ok(resized.frame.cx > image.frame.cx);
  assert.ok(Math.abs(resized.frame.cx / resized.frame.cy - image.frame.cx / image.frame.cy) < 0.00001);
  await clickEditorButton(page, "元に戻す");
  assert.deepEqual(await state(), image);
  await clickEditorButton(page, "切り抜き");
  await dragHandle("画像の右を切り抜き", -40, 0);
  resized = await state();
  assert.ok(resized.crop.right > image.crop.right && resized.frame.cx < image.frame.cx);
  const frame = (await page.locator(`.pg-canvas .cx-element[data-element-id="${image.id}"]`).boundingBox())!;
  await page.mouse.move(frame.x + frame.width / 2, frame.y + frame.height / 2);
  await page.mouse.down();
  await page.mouse.move(frame.x + frame.width / 2 + 20, frame.y + frame.height / 2, { steps: 5 });
  await page.mouse.up();
  assert.ok((await state()).crop.left < resized.crop.left);
  assert.deepEqual((await state()).frame, resized.frame);
  await clickEditorButton(page, "切り抜きを完了");
  image = await state();
  const portrait = new PNG({ width: 40, height: 80 });
  portrait.data.fill(180);
  const replacing = page.waitForEvent("filechooser");
  await clickEditorButton(page, "画像を差し替え");
  await (await replacing).setFiles({ name: "portrait.png", mimeType: "image/png", buffer: PNG.sync.write(portrait) });
  await page.waitForFunction((id) => window.playground.canvas.editor.deck.assets.at(-1)?.id !== id, image.assetId);
  assert.deepEqual((await state()).frame, image.frame, "画像差し替えで枠を保つ");
  assert.ok((await state()).crop.top > 0);
  await clickEditorButton(page, "元に戻す");
  assert.deepEqual(await state(), image);
  await clickEditorButton(page, "画像全体を表示");
  assert.deepEqual(Object.values((await state()).crop), [0, 0, 0, 0]);
  assert.ok(Math.abs((await state()).frame.cx / (await state()).frame.cy - 2) < 0.00001);
  await clickEditorButton(page, "元に戻す");
  await clickEditorButton(page, "枠いっぱいに表示");
  assert.deepEqual((await state()).frame, image.frame);
  const download = page.waitForEvent("download");
  await clickEditorButton(page, "PowerPoint（.pptx）");
  const pptx = readFileSync((await (await download).path())!);
  const parts = unzipSync(pptx);
  assert.ok(Object.entries(parts).some(([name, data]) => name.startsWith("ppt/media/") && Buffer.from(data).equals(bytes)));
  const before = await page.evaluate(() => JSON.stringify(window.playground.canvas.editor.deck));
  const saving = page.waitForEvent("download");
  await clickEditorButton(page, "保存");
  const archive = readFileSync((await (await saving).path())!);
  await page.reload();
  const opening = page.waitForEvent("filechooser");
  await clickEditorButton(page, "文書を開く");
  await (await opening).setFiles({ name: "document.ptica", mimeType: "application/zip", buffer: archive });
  await expect.poll(() => page.evaluate(() => JSON.stringify(window.playground.canvas.editor.deck))).toBe(before);
  const afterDownload = page.waitForEvent("download");
  await clickEditorButton(page, "PowerPoint（.pptx）");
  assert.deepEqual(readFileSync((await (await afterDownload).path())!), pptx);
  assert.ok(
    await page.evaluate(async () => {
      const pg = window.playground;
      const deck = pg.canvas.editor.deck;
      try {
        await pg.open(new Uint8Array([1, 2, 3]));
      } catch {
        return pg.canvas.editor.deck === deck;
      }
      return false;
    }),
  );
  // 画像の入力枠を選んで画像を挿入すると、同じIDと位置のまま画像に置き換わり、1回のUndoで入力枠に戻る。
  const placeholder = await page.evaluate(
    async (data) => {
      const pg = window.playground;
      const slide = pg.canvas.editor.deck.slides[pg.canvas.state.slideIndex]!;
      const frame = { x: 600000, y: 600000, cx: 2000000, cy: 1000000, rot: 0, flipH: false, flipV: false };
      const source = slide.elements.find((el) => el.type === "shape" && el.text)!;
      const id = "media-check-picture";
      const inserted = pg.canvas.editor.transact({
        operations: [
          {
            type: "insertElement",
            slideId: slide.id,
            parentId: null,
            index: slide.elements.length,
            element: { ...structuredClone(source), id, name: "図", frame, placeholder: { kind: "picture" } },
          },
        ],
      });
      if (!inserted.ok) throw new Error(JSON.stringify(inserted.errors));
      pg.canvas.select([id]);
      const before = JSON.stringify(pg.canvas.editor.deck);
      await pg.canvas.images.insert(new File([new Uint8Array(data)], "picture.png", { type: "image/png" }));
      const element = pg.canvas.editor.deck.slides[pg.canvas.state.slideIndex]!.elements.find((el) => el.id === id)!;
      const replaced = {
        type: element.type,
        frame: element.frame,
        name: element.name,
        placeholder: element.placeholder,
        selected: pg.canvas.state.selection,
      };
      pg.canvas.undo();
      return { replaced, frame, restored: JSON.stringify(pg.canvas.editor.deck) === before };
    },
    [...bytes],
  );
  assert.deepEqual(placeholder.replaced, {
    type: "image",
    frame: placeholder.frame,
    name: "図",
    placeholder: { kind: "picture" },
    selected: ["media-check-picture"],
  });
  assert.ok(placeholder.restored, "入力枠への画像の挿入を1回のUndoで戻す");
  console.log("文書: 保存・ページ再読み込み後の復元・PPTXバイト一致・失敗時の文書保持が合格");
  console.log("画像: 挿入・枠を保つ差し替え・全体表示・ドラッグ拡大縮小/切り取り/移動・Escape・Undo/Redo・PPTX埋め込みが合格");
});

for (const [edge, label, dy] of [
  ["top", "上", 40],
  ["bottom", "下", -40],
] as const) {
  test(`ホストの画像サイズ制約があっても${label}辺のクロップで画像本体を縮小しない`, async ({ page }) => {
    await page.goto(serverURL("playground"));
    // VSCode Webviewの既定スタイルを再現する。
    // https://github.com/microsoft/vscode/blob/main/src/vs/workbench/contrib/webview/browser/pre/index.html
    await page.addStyleTag({ content: "img, video { max-width: 100%; max-height: 100%; }" });
    const png = new PNG({ width: 400, height: 400 });
    png.data.fill(255);
    await insertImageFile(page, { name: "crop.png", mimeType: "image/png", buffer: PNG.sync.write(png) });
    await page.waitForFunction(() => {
      const canvas = window.playground.canvas;
      return canvas.editor.deck.slides[canvas.state.slideIndex]!.elements.some(
        (el) => el.id === canvas.state.selection[0] && el.type === "image",
      );
    });
    const state = () =>
      page.evaluate(() => {
        const canvas = window.playground.canvas;
        return canvas.editor.deck.slides[canvas.state.slideIndex]!.elements.find(
          (el) => el.id === canvas.state.selection[0],
        ) as ImageElement;
      });
    const before = await state();
    const image = page.locator(`.pg-canvas .cx-element[data-element-id="${before.id}"] img`);
    await image.evaluate((img: HTMLImageElement) => img.decode());
    const bounds = (await image.boundingBox())!;
    const unchangedImage = async () => {
      const actual = (await image.boundingBox())!;
      for (const key of ["x", "y", "width", "height"] as const)
        assert.ok(
          Math.abs(actual[key] - bounds[key]) < 0.1,
          `${label}辺のクロップで画像本体の${key}を保つ: ${actual[key]} / ${bounds[key]}`,
        );
    };
    await clickEditorButton(page, "切り抜き");
    const handle = page.getByRole("button", { name: `画像の${label}を切り抜き`, exact: true });
    const box = (await handle.boundingBox())!;
    await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2);
    await page.mouse.down();
    await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2 + dy, { steps: 5 });
    await unchangedImage();
    await page.mouse.up();
    const after = await state();
    assert.ok(after.crop[edge] > before.crop[edge], "操作した辺の切り取り率が増える");
    assert.ok(after.frame.cy < before.frame.cy, "表示枠の高さだけが減る");
    await unchangedImage();
    await clickEditorButton(page, "元に戻す");
    assert.deepEqual(await state(), before);
    await unchangedImage();
    await clickEditorButton(page, "やり直す");
    assert.deepEqual(await state(), after);
    await unchangedImage();
  });
}

test("images dropped on a picture placeholder go where they were dropped", async ({ page }) => {
  // The first image fills the picture placeholder under the pointer, and the second goes on the same slide, even
  // when the person selects a placeholder on another slide while the files are read.
  const png = new PNG({ width: 80, height: 40 });
  png.data.fill(255);
  await page.goto(serverURL("playground"));
  const errors: string[] = [];
  page.on("pageerror", (error) => errors.push(error.message));
  const result = await page.evaluate(
    async (data) => {
      const canvas = window.playground.canvas;
      const first = canvas.editor.deck.slides[0]!;
      const source = first.elements.find((el) => el.type === "shape" && el.text)!;
      const frame = { x: 600000, y: 600000, cx: 2000000, cy: 1000000, rot: 0, flipH: false, flipV: false };
      const placeholder = (id: string) => ({ ...structuredClone(source), id, name: id, frame, placeholder: { kind: "picture" as const } });
      const added = canvas.editor.transact({
        operations: [
          { type: "insertElement", slideId: first.id, parentId: null, index: first.elements.length, element: placeholder("drop-a") },
          { type: "insertSlide", index: 1, slide: { ...structuredClone(first), id: "drop-slide", elements: [placeholder("drop-b")] } },
        ],
      });
      if (!added.ok) throw new Error(JSON.stringify(added.errors));
      canvas.selectSlide(0);
      // Hold the read of the first file until the person has selected the placeholder on the other slide.
      const read = File.prototype.arrayBuffer;
      // The ES2023 library of the tests does not declare Promise.withResolvers.
      let start!: () => void, release!: () => void;
      const started = new Promise<void>((resolve) => {
        start = resolve;
      });
      const held = new Promise<void>((resolve) => {
        release = resolve;
      });
      File.prototype.arrayBuffer = async function (this: File) {
        File.prototype.arrayBuffer = read;
        start();
        await held;
        return read.call(this);
      };
      const files = new DataTransfer();
      for (const name of ["first.png", "second.png"]) files.items.add(new File([new Uint8Array(data)], name, { type: "image/png" }));
      const assets = canvas.editor.deck.assets.length;
      const under = document.querySelector('.pg-canvas [data-element-id="drop-a"]')!;
      const { x, y } = under.getBoundingClientRect();
      under.dispatchEvent(new DragEvent("drop", { dataTransfer: files, clientX: x + 5, clientY: y + 5, bubbles: true, cancelable: true }));
      await started;
      canvas.selectSlide(1);
      canvas.select(["drop-b"]);
      release();
      for (let i = 0; i < 100 && canvas.editor.deck.assets.length < assets + 2; i++)
        await new Promise((resolve) => setTimeout(resolve, 50));
      const deck = canvas.editor.deck;
      const summary = (slide: (typeof deck.slides)[number]) =>
        slide.elements
          .filter((el) => el.id.startsWith("drop-") || el.type === "image")
          .map((el) => ({ id: el.id.startsWith("drop-") ? el.id : "new", type: el.type, name: el.name ?? null }));
      const initial = {
        first: summary(deck.slides[0]!),
        other: summary(deck.slides[1]!),
        assets: deck.assets.length - assets,
      };
      // An external edit can move the placeholder itself before decoding finishes.
      canvas.selectSlide(1);
      canvas.select(["drop-b"]);
      const pending = canvas.images.insert(files.files[0]!);
      const moved = canvas.editor.transact({
        operations: [{ type: "moveElement", elementId: "drop-b", slideId: first.id, parentId: null, index: 0 }],
      });
      if (!moved.ok) throw new Error(JSON.stringify(moved.errors));
      const refused = (await pending) === false;
      return {
        ...initial,
        refused,
        unchanged: canvas.editor.deck.assets.length === deck.assets.length && canvas.editor.deck.slides[0]!.elements[0]!.type === "shape",
      };
    },
    [...PNG.sync.write(png)],
  );
  assert.ok(result.refused && result.unchanged, "moving the target cancels insertion without adding an asset");
  assert.deepEqual(result.first, [
    { id: "drop-a", type: "image", name: "drop-a" },
    { id: "new", type: "image", name: "second.png" },
  ]);
  assert.deepEqual(result.other, [{ id: "drop-b", type: "shape", name: "drop-b" }], "the placeholder selected later stays");
  assert.equal(result.assets, 2);
  assert.deepEqual(errors, []);
});
