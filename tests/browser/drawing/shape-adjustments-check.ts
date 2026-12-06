import assert from "node:assert/strict";
import { mkdirSync, writeFileSync } from "node:fs";
import { shapeAdjustmentValues } from "../../../packages/core/src/index.ts";
import { officeCanvasOptions } from "../../../packages/extension-office/src/canvas.ts";
import {
  createEmptyDeck,
  createFrame,
  createShape,
  createSlide,
  points,
  type ShapeElement,
} from "../../../packages/extension-office/src/model.ts";
import { exportPptx, importPptx } from "../../../packages/extension-office/src/pptx.ts";
import { timeBudget } from "../../../tools/timing-budget.ts";
import { setEditorProperty } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1400, height: 1000 } });

test("shape-adjustments-check", async ({ context }) => {
  const url = serverURL("playground");

  const page = await context.newPage(),
    errors: string[] = [];
  page.setDefaultTimeout(10000);
  page.on("pageerror", (e) => errors.push(e.message));
  await page.goto(url);
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createShape("round", "roundRect", createFrame(points(100), points(80), points(240), points(150))),
      createShape("arrow", "rightArrow", createFrame(points(420), points(80), points(240), points(150))),
      createShape("arc", "blockArc", createFrame(points(100), points(320), points(240), points(150))),
    ]),
  );
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  const state = () => page.evaluate(() => window.playground.canvas.editor.drawingDeck());
  const select = (id: string) => page.evaluate((id) => window.playground.canvas.select([id]), id);
  await select("round");
  await setEditorProperty(page, "角丸半径(短辺の%)", "25");
  assert.equal(((await state()).slides[0]!.elements[0] as ShapeElement).adjustments.adj, 25000);
  const before = await state();
  const drag = async (dx: number, dy: number, cancel = false) => {
    const bounds = await page.locator('[data-handle="adjust:0"]').boundingBox();
    assert.ok(bounds);
    const x = bounds.x + bounds.width / 2,
      y = bounds.y + bounds.height / 2;
    await page.mouse.move(x, y);
    await page.mouse.down();
    await page.mouse.move(x + dx, y + dy, { steps: 5 });
    assert.deepEqual(await state(), before, "プレビュー中は文書を変更しない");
    if (cancel) await page.keyboard.press("Escape");
    await page.mouse.up();
  };
  await drag(20, 0, true);
  assert.deepEqual(await state(), before);
  await drag(20, 0);
  const changed = await state();
  assert.ok((changed.slides[0]!.elements[0] as ShapeElement).adjustments.adj! > 25000);
  assert.deepEqual(changed.slides[0]!.elements[0]!.frame, before.slides[0]!.elements[0]!.frame);
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.deepEqual(await state(), before);
  await page.getByRole("button", { name: "やり直し", exact: true }).click();
  assert.deepEqual(await state(), changed);
  await page.locator('[data-handle="adjust:0"]').focus();
  await page.keyboard.press("ArrowRight");
  const keyed = await state();
  assert.ok(
    (keyed.slides[0]!.elements[0] as ShapeElement).adjustments.adj! > (changed.slides[0]!.elements[0] as ShapeElement).adjustments.adj!,
  );
  assert.deepEqual(keyed.slides[0]!.elements[0]!.frame, changed.slides[0]!.elements[0]!.frame);
  await page.getByRole("button", { name: "図形の調整をリセット", exact: true }).click();
  assert.deepEqual(((await state()).slides[0]!.elements[0] as ShapeElement).adjustments, {});
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.deepEqual(await state(), keyed);
  await select("arrow");
  await setEditorProperty(page, "調整点1の縦方向(%)", "30");
  await select("arc");
  await setEditorProperty(page, "調整点2の角度(度)", "300");
  const saved = await state();
  await page.evaluate(async () => {
    const ui = window.playground;
    await ui.open(ui.save());
  });
  assert.deepEqual(await state(), saved);
  mkdirSync("out", { recursive: true });
  const pptx = exportPptx(saved);
  assert.deepEqual(pptx.diagnostics, []);
  writeFileSync("out/shape-adjustments.pptx", pptx.data);
  const imported = importPptx(pptx.data);
  assert.deepEqual(imported.diagnostics, []);
  assert.deepEqual(
    imported.deck.slides[0]!.elements.map((e) => (e as ShapeElement).adjustments),
    saved.slides[0]!.elements.map((e) => shapeAdjustmentValues(e as ShapeElement)),
  );
  await select("arc");
  await page.screenshot({ path: "out/shape-adjustments.png" });
  assert.deepEqual(errors, []);
  // The canvas computes the adjusted shape on every pointer move while a handle is dragged. Time that computation in
  // this process, through the same canvas options, for circularArrow, the preset with the most guides.
  const { handles: shapeHandles, move } = officeCanvasOptions.adjustments;
  const arrow = createShape("circular", "circularArrow", createFrame(points(100), points(80), points(240), points(150)));
  const handles = shapeHandles(arrow);
  const times: number[] = [];
  for (let i = 0; i < 26; i++) {
    const handle = handles[i % handles.length]!;
    const start = performance.now();
    move(arrow, handle.index, { x: handle.x + 12700 * (i + 1), y: handle.y - 6350 * (i + 1) });
    if (i >= 5) times.push(performance.now() - start);
  }
  // 21 samples, so index 10 is the median.
  timeBudget("circularArrow adjustment handle move computation (median)", times.sort((a, b) => a - b)[10]!, 16);
  console.log("図形調整: ハンドル・数値入力・プレビュー・キャンセル・Undo/Redo・キーボード・リセット・保存・PPTXが合格");
});
