import assert from "node:assert/strict";
import type { TableElement } from "../../../packages/extension-office/src/model.ts";
import { clickEditorButton } from "../../playwright/editor-controls.ts";
import { measurementFonts, serverURL, test } from "../../playwright/fixtures.ts";

test.use({
  viewport: { width: 1600, height: 1100 },
  launchOptions: measurementFonts,
});

test("table-edit-check", async ({ context }) => {
  const url = serverURL("playground");

  const page = await context.newPage();
  page.setDefaultTimeout(15000);
  await page.goto(url);
  await page.getByRole("button", { name: "表を挿入", exact: true }).click();
  const id = await page.evaluate(() => window.playground.canvas.state.selection[0]!);
  const state = () =>
    page.evaluate(
      (id) => window.playground.canvas.editor.deck.slides.flatMap((s) => s.elements).find((el) => el.id === id) as TableElement,
      id,
    );
  const cell = (id: string) => page.locator(`.pg-canvas [data-cell-id="${id}"]`);
  const paste = (text: string) =>
    page.evaluate((text) => {
      const data = new DataTransfer();
      data.setData("text/plain", text);
      (document.activeElement ?? document).dispatchEvent(
        new ClipboardEvent("paste", { clipboardData: data, bubbles: true, cancelable: true }),
      );
    }, text);
  const drag = async (node: ReturnType<typeof page.locator>, dx: number, dy: number, position = { x: 0.5, y: 0.5 }, cancel = false) => {
    await node.scrollIntoViewIfNeeded();
    const box = (await node.boundingBox())!;
    const x = box.x + box.width * position.x,
      y = box.y + box.height * position.y;
    await page.mouse.move(x, y);
    await page.mouse.down();
    await page.mouse.move(x + dx, y + dy, { steps: 5 });
    if (cancel) await page.keyboard.press("Escape");
    await page.mouse.up();
  };
  const initial = await state();
  assert.equal(
    await page
      .locator('.pg-table-move, [data-handle^="column:"]:not([data-table-border]), [data-handle^="row:"]:not([data-table-border])')
      .count(),
    0,
  );
  assert.equal(await page.locator('[data-handle^="table:"]').count(), 8);
  for (const [axis, index] of [
    ["column", 0],
    ["row", 0],
    ["column", 2],
    ["row", 2],
  ] as const) {
    const vertical = axis === "column";
    const line = page.locator(`[data-table-border="${axis}:${index}"]`);
    assert.equal(await line.evaluate((node) => getComputedStyle(node).cursor), vertical ? "col-resize" : "row-resize");
    await drag(line, vertical ? 24 : 0, vertical ? 0 : 24, { x: 0.25, y: 0.25 });
    const resized = await state();
    assert.deepEqual(
      resized.columns.map((c) => c.width),
      initial.columns.map((c) => c.width).map((v, i) => v + (vertical && i === index ? 24 * 12700 : 0)),
    );
    assert.deepEqual(
      resized.rows.map((r) => r.height),
      initial.rows.map((r) => r.height).map((v, i) => v + (!vertical && i === index ? 24 * 12700 : 0)),
    );
    assert.deepEqual(resized.cells, initial.cells);
    assert.equal(resized.frame.x, initial.frame.x);
    assert.equal(resized.frame.y, initial.frame.y);
    await page.getByRole("button", { name: "元に戻す", exact: true }).click();
    assert.deepEqual(await state(), initial);
    await page.getByRole("button", { name: "やり直し", exact: true }).click();
    assert.deepEqual(await state(), resized);
    await page.getByRole("button", { name: "元に戻す", exact: true }).click();
    await drag(line, vertical ? 20 : 0, vertical ? 0 : 20, { x: 0.25, y: 0.25 }, true);
    assert.deepEqual(await state(), initial, "セル境界のEscape取り消し");
  }
  await drag(page.locator('[data-table-border="row:0"]'), 0, -500, { x: 0.25, y: 0.5 });
  assert.ok((await state()).rows.map((r) => r.height)[0]! > 1, "内側の行高変更でも文字の高さを確保");
  assert.deepEqual((await state()).rows.map((r) => r.height).slice(1), initial.rows.map((r) => r.height).slice(1));
  // 文字の高さより縮められないドラッグは文書を変えないので、Undoの段を増やさない。
  assert.deepEqual(await state(), initial);
  await cell(initial.cells[0]!.id).click();
  await cell(initial.cells[4]!.id).click({ modifiers: ["Shift"] });
  await clickEditorButton(page, "セルを結合");
  const mergedGrid = await state();
  const mergedNode = cell(initial.cells[0]!.id);
  assert.equal(await page.locator('[data-table-border="column:0"]').count(), 1);
  assert.equal(await page.locator('[data-table-border="row:0"]').count(), 1);
  for (const point of [
    { x: 0.5, y: 0.25 },
    { x: 0.25, y: 0.5 },
  ]) {
    await mergedNode.scrollIntoViewIfNeeded();
    const box = (await mergedNode.boundingBox())!;
    assert.equal(
      await page.evaluate(({ x, y }) => document.elementFromPoint(x, y)?.closest("[data-table-border]") !== null, {
        x: box.x + box.width * point.x,
        y: box.y + box.height * point.y,
      }),
      false,
      "結合で消えた罫線はつかめない",
    );
    await drag(mergedNode, 10, 0, point);
    assert.deepEqual(await state(), mergedGrid, "結合セル内のドラッグは寸法を変えない");
  }
  for (const axis of ["column", "row"] as const) {
    await drag(page.locator(`[data-table-border="${axis}:0"]`), axis === "column" ? 20 : 0, axis === "row" ? 20 : 0);
    const resized = await state();
    assert.deepEqual(resized.cells, mergedGrid.cells, "結合に隣接した罫線でも結合・本文を維持");
    assert.equal(
      axis === "column" ? resized.columns.map((c) => c.width)[0] : resized.rows.map((r) => r.height)[0],
      (axis === "column" ? mergedGrid.columns.map((c) => c.width)[0]! : mergedGrid.rows.map((r) => r.height)[0]!) + 20 * 12700,
    );
    await page.getByRole("button", { name: "元に戻す", exact: true }).click();
    assert.deepEqual(await state(), mergedGrid);
  }
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.deepEqual(await state(), initial);
  await page.evaluate((id) => {
    const pg = window.playground;
    const table = pg.canvas.editor.deck.slides.flatMap((s) => s.elements).find((el) => el.id === id) as TableElement;
    const cells = table.cells.map((c) => ({
      ...c,
      borders: { left: { kind: "none" }, right: { kind: "none" }, top: { kind: "none" }, bottom: { kind: "none" } } as const,
    }));
    const result = pg.canvas.editor.transact({ operations: [{ type: "setElementProps", elementId: id, props: { cells } }] });
    if (!result.ok) throw new Error(JSON.stringify(result.errors));
  }, id);
  const borderless = await state();
  for (const [axis, index] of [
    ["column", 0],
    ["row", 0],
    ["column", 2],
    ["row", 2],
  ] as const) {
    const vertical = axis === "column";
    const boundary = page.locator(`[data-table-border="${axis}:${index}"]`);
    await boundary.hover({ position: vertical ? { x: 3, y: 10 } : { x: 10, y: 3 } });
    assert.notEqual(await boundary.evaluate((node) => getComputedStyle(node).backgroundColor), "rgba(0, 0, 0, 0)", "境界をホバーで示す");
    await drag(boundary, vertical ? 24 : 0, vertical ? 0 : 24, { x: 0.25, y: 0.25 });
    const resized = await state();
    assert.deepEqual(
      resized.columns,
      borderless.columns.map((c, i) => ({ ...c, width: c.width + (vertical && i === index ? 24 * 12700 : 0) })),
    );
    assert.deepEqual(
      resized.rows,
      borderless.rows.map((r, i) => ({ ...r, height: r.height + (!vertical && i === index ? 24 * 12700 : 0) })),
    );
    assert.deepEqual(resized.cells, borderless.cells, "罫線の書式・本文を変えない");
    await page.getByRole("button", { name: "元に戻す", exact: true }).click();
    assert.deepEqual(await state(), borderless);
  }
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.deepEqual(await state(), initial);
  // 移動量そのものの検証では、別テストで確認するスナップをAltで解除する。
  await page.keyboard.down("Alt");
  for (const edge of ["top", "bottom", "left", "right"]) {
    await drag(page.locator(`[data-table-edge="${edge}"]`), 20, 15, { x: 0.25, y: 0.25 });
    assert.deepEqual(
      (await state()).frame,
      { ...initial.frame, x: initial.frame.x + 20 * 12700, y: initial.frame.y + 15 * 12700 },
      `moves by the ${edge} edge`,
    );
    await page.getByRole("button", { name: "元に戻す", exact: true }).click();
    assert.deepEqual(await state(), initial);
  }
  await page.keyboard.up("Alt");
  for (const [direction, label] of [
    ["nw", "左上"],
    ["n", "上中央"],
    ["ne", "右上"],
    ["w", "左中央"],
    ["e", "右中央"],
    ["sw", "左下"],
    ["s", "下中央"],
    ["se", "右下"],
  ]) {
    const dx = direction!.includes("w") ? -20 : direction!.includes("e") ? 20 : 0;
    const dy = direction!.includes("n") ? -15 : direction!.includes("s") ? 15 : 0;
    await drag(page.getByRole("button", { name: `表の${label}を拡大縮小`, exact: true }), dx, dy);
    const resized = await state();
    assert.deepEqual(
      resized.frame,
      {
        ...initial.frame,
        x: initial.frame.x + Math.min(0, dx) * 12700,
        y: initial.frame.y + Math.min(0, dy) * 12700,
        cx: initial.frame.cx + Math.abs(dx) * 12700,
        cy: initial.frame.cy + Math.abs(dy) * 12700,
      },
      `${label}のハンドル`,
    );
    assert.deepEqual(resized.cells, initial.cells);
    await page.getByRole("button", { name: "元に戻す", exact: true }).click();
    assert.deepEqual(await state(), initial);
    await page.getByRole("button", { name: "やり直し", exact: true }).click();
    assert.deepEqual(await state(), resized);
    await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  }
  // 新規表は既に1行分の高さなので、縮小の試験には先に余裕を作る。
  await drag(page.getByRole("button", { name: "表の下中央を拡大縮小", exact: true }), 0, 60);
  const enlarged = await state();
  const topHandle = page.getByRole("button", { name: "表の上中央を拡大縮小", exact: true });
  await topHandle.scrollIntoViewIfNeeded();
  const topBox = (await topHandle.boundingBox())!;
  await page.mouse.move(topBox.x + topBox.width / 2, topBox.y + topBox.height / 2);
  await page.mouse.down();
  await page.mouse.move(topBox.x + topBox.width / 2, topBox.y + topBox.height / 2 + 500, { steps: 5 });
  const tableNode = page.locator(`.pg-canvas .cx-element[data-element-id="${id}"]`);
  const previewBox = (await tableNode.boundingBox())!;
  assert.deepEqual(await state(), enlarged, "プレビュー中は文書を変えない");
  await page.mouse.up();
  const shrunk = await state();
  const committedBox = (await tableNode.boundingBox())!;
  assert.equal(shrunk.frame.y + shrunk.frame.cy, enlarged.frame.y + enlarged.frame.cy, "最小行高でも下端を固定");
  assert.ok(
    shrunk.frame.cy > shrunk.rows.map((r) => r.height).length && shrunk.frame.cy < enlarged.frame.cy,
    "文字が収まる高さで縮小を止める",
  );
  assert.ok(Math.abs(previewBox.height - committedBox.height) < 0.1, "確定前後で高さが跳ねない");
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.deepEqual(await state(), enlarged);
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.deepEqual(await state(), initial);
  await drag(page.getByRole("button", { name: "表の右下を拡大縮小", exact: true }), 20, 15, undefined, true);
  assert.deepEqual(await state(), initial, "Escapeでサイズ変更を取り消す");
  await drag(page.locator('[data-table-edge="top"]'), 20, 15, { x: 0.25, y: 0.5 }, true);
  assert.deepEqual(await state(), initial, "Escapeで外枠移動を取り消す");
  let table = await state();
  await cell(table.cells[0]!.id).click();
  await paste('甲\t乙\n丙\t"複数\n行"');
  table = await state();
  assert.equal(table.cells[0]!.text.paragraphs[0]!.inlines[0]?.type, "text");
  assert.equal(table.cells[4]!.text.paragraphs.length, 2);
  await cell(table.cells[4]!.id).click({ modifiers: ["Shift"] });
  const copied = await page.evaluate(() => {
    const data = new DataTransfer();
    (document.activeElement ?? document).dispatchEvent(
      new ClipboardEvent("copy", { clipboardData: data, bubbles: true, cancelable: true }),
    );
    return data.getData("text/plain");
  });
  assert.equal(copied, '甲\t乙\r\n丙\t"複数\n行"');
  const before = JSON.stringify(table);
  await page.keyboard.press("Delete");
  table = await state();
  assert.equal(table.cells.length, 9);
  assert.ok(table.cells.every((c) => c.text.paragraphs[0]!.inlines.length === 0));
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.equal(JSON.stringify(await state()), before);
  await cell(table.cells[0]!.id).dblclick();
  await page.keyboard.press("Tab");
  assert.equal(await page.locator('[contenteditable="true"]').evaluate((el) => el.parentElement!.dataset.cellId), table.cells[1]!.id);
  await page.keyboard.press("Shift+Tab");
  assert.equal(await page.locator('[contenteditable="true"]').evaluate((el) => el.parentElement!.dataset.cellId), table.cells[0]!.id);
  await page.keyboard.press("Escape");
  await page.locator('[data-table-edge="top"]').click({ position: { x: 20, y: 3 } });
  await page.keyboard.press("Delete");
  assert.equal(await state(), undefined);
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.equal(JSON.stringify(await state()), before);
  table = await state();
  await cell(table.cells[0]!.id).click();
  const rowBefore = table.rows.map((r) => r.height)[0]!;
  await paste(`"${Array.from({ length: 12 }, (_, i) => `長い文章${i}、句読点も含めて。`).join("\n")}"`);
  table = await state();
  assert.ok(table.rows.map((r) => r.height)[0]! > rowBefore, "長文貼り付けで行が拡張する");
  const grown = JSON.stringify(table);
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.equal(JSON.stringify(await state()), before, "文字と行高を同時に戻す");
  await page.getByRole("button", { name: "やり直し", exact: true }).click();
  assert.equal(JSON.stringify(await state()), grown);
  await cell(table.cells[0]!.id).click();
  await page.keyboard.press("Delete");
  assert.equal((await state()).rows.map((r) => r.height)[0], table.rows.map((r) => r.height)[0], "文字削除では縮めない");
  await page.getByRole("button", { name: "内容に合わせて行高を調整", exact: true }).click();
  assert.ok((await state()).rows.map((r) => r.height)[0]! < table.rows.map((r) => r.height)[0]!, "明示した調整は縮小する");
  table = await state();
  const handle = page.locator('[data-table-border="column:0"]');
  await handle.scrollIntoViewIfNeeded();
  const bounds = (await handle.boundingBox())!;
  await page.mouse.move(bounds.x + bounds.width / 2, bounds.y + bounds.height / 2);
  await page.mouse.down();
  await page.mouse.move(bounds.x + bounds.width / 2 + 30, bounds.y + bounds.height / 2, { steps: 5 });
  await page.mouse.up();
  assert.equal((await state()).columns.map((c) => c.width)[0], table.columns.map((c) => c.width)[0]! + 30 * 12700);
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.deepEqual(await state(), table);
  await cell(table.cells[0]!.id).click();
  await cell(table.cells[3]!.id).click({ modifiers: ["Shift"] });
  await clickEditorButton(page, "セルを結合");
  table = await state();
  const merged = table.cells.find((c) => c.row === 0 && c.column === 0)!;
  assert.equal(merged.rowSpan, 2);
  await cell(merged.id).click();
  // バブルのメニューで結合した直後も、セルのクリックで本文へフォーカスが戻り、貼り付けが届く。
  const beforePaste = JSON.stringify(await state());
  await paste(`"${Array.from({ length: 10 }, (_, i) => `結合したセルの文章${i}。`).join("\n")}"`);
  table = await state();
  assert.notEqual(JSON.stringify(table), beforePaste, "結合セルをクリックした後の貼り付けを反映する");
  const fits = await cell(merged.id).evaluate((node) => {
    const paragraphs = [...node.querySelectorAll(".cx-p")];
    return paragraphs.at(-1)!.getBoundingClientRect().bottom <= node.getBoundingClientRect().bottom + 0.5;
  });
  assert.ok(fits, "縦結合セルの文章がセル高に収まる");
  const beforeTyping = JSON.stringify(table);
  await cell(merged.id).dblclick();
  await page.keyboard.press("Control+End");
  await page.keyboard.press("Enter");
  await page.keyboard.insertText("追加した行");
  await page.keyboard.press("Escape");
  const typed = await state();
  assert.ok(typed.frame.cy > table.frame.cy, "通常の文字編集でも拡張する");
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  // 改段落とその後の文字は別のUndo単位になる場合がある。
  if (JSON.stringify(await state()) !== beforeTyping) await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.equal(JSON.stringify(await state()), beforeTyping);
  console.log(
    "表: TSVコピー/貼り付け・消去と削除・Tab移動・行高自動拡張・縦結合・縮小・セル境界（罫線なし・最終行列）・結合部の選択・外枠移動・8方向リサイズ・最小行高・Undoが合格",
  );
});
