import assert from "node:assert/strict";
import { mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { tableCellFrame } from "@ptica/core/engine";
import type { TableElement } from "@ptica/extension-office/model";
import { strFromU8, unzipSync } from "fflate";
import { deck } from "../../../packages/ooxml/examples/table-deck.ts";
import { exportPptx } from "../../fixtures/office-sdk.ts";
import { clickEditorButton, clickTableAction, insertWithTool, openSection, setEditorProperty } from "../../playwright/editor-controls.ts";
import { measurementFonts, serverURL, test } from "../../playwright/fixtures.ts";

test.use({
  viewport: { width: 1500, height: 1100 },
  launchOptions: measurementFonts,
});

test("table-check", async ({ context }) => {
  // 表の操作・結合セルのDOM座標・IME入力・文書保存・PPTX出力を実ブラウザで検証する。

  mkdirSync("out", { recursive: true });
  writeFileSync("out/tables.pptx", (await exportPptx(deck)).data);
  const url = serverURL("table");

  const page = await context.newPage();
  page.setDefaultTimeout(15000);
  page.on("pageerror", (error) => console.error(error));
  await page.goto(url);
  console.log("表フィクスチャを表示");
  for (const [index, slide] of deck.slides.entries()) {
    await page.evaluate((index) => window.playground.canvas.selectSlide(index), index);
    const table = slide.elements[0] as TableElement;
    const bounds = await page.locator(`.pg-canvas [data-element-id="${table.id}"]`).boundingBox();
    assert.ok(bounds);
    const scale = 960 / deck.slideSize.cx;
    for (const cell of table.cells) {
      const expected = tableCellFrame(table, cell);
      const actual = await page.locator(`.pg-canvas [data-cell-id="${cell.id}"]`).boundingBox();
      assert.ok(actual);
      for (const [got, want] of [
        [actual.x - bounds.x, expected.x * scale],
        [actual.y - bounds.y, expected.y * scale],
        [actual.width, expected.cx * scale],
        [actual.height, expected.cy * scale],
      ])
        assert.ok(Math.abs(got! - want!) < 0.1, `セル ${cell.id} の座標・寸法が一致する`);
    }
  }
  console.log("結合セルの座標を確認");
  await insertWithTool(page, "表", "3行 × 3列");
  const id = await page.evaluate(() => window.playground.canvas.state.selection[0]!);
  const tableLocator = page.locator(`.pg-canvas .cx-element[data-element-id="${id}"]`);
  const state = () =>
    page.evaluate(
      (id) => window.playground.canvas.editor.deck.slides.flatMap((s) => s.elements).find((el) => el.id === id) as TableElement,
      id,
    );
  let table = await state();
  const initialTable = table;
  assert.ok(
    table.rows
      .map((r) => r.height)
      .every((height) => height === table.rows.map((r) => r.height)[0] && height > 18 * 12700 && height < 45 * 12700),
  );
  assert.ok(table.columns.map((c) => c.width).every((width) => width > 18 * 12700 * 6 && width < 18 * 12700 * 10));
  assert.equal(
    table.frame.cy,
    table.rows.map((r) => r.height).reduce((a, b) => a + b, 0),
  );
  for (const cell of table.cells) {
    assert.deepEqual(cell.fill, cell.row === 0 ? { kind: "solid", color: { kind: "rgb", value: "E8E8E8" } } : { kind: "none" });
    assert.equal(cell.text.paragraphs[0]!.endStyle.bold, cell.row === 0);
    assert.equal(
      await tableLocator.locator(`[data-cell-id="${cell.id}"]`).evaluate((node) => getComputedStyle(node).backgroundColor),
      cell.row === 0 ? "rgb(232, 232, 232)" : "rgba(0, 0, 0, 0)",
    );
  }
  await page.evaluate(async (id) => {
    const pg = window.playground;
    await pg.open(pg.save());
    pg.canvas.selectSlide(pg.canvas.editor.deck.slides.findIndex((s) => s.elements.some((el) => el.id === id)));
    pg.canvas.select([id]);
  }, id);
  assert.deepEqual(await state(), initialTable, "空セルの初期書式・行列寸法を保存再読込で保持");
  await tableLocator.screenshot({ path: "out/table-defaults.png" });
  const insertedDeck = await page.evaluate(() => window.playground.canvas.editor.deck);
  writeFileSync("out/table-defaults.pptx", (await exportPptx(insertedDeck)).data);
  console.log("新規表の文字サイズに合った寸法・透明背景・ヘッダー書式を確認");
  const first = table.cells[0]!.id,
    other = table.cells[4]!.id;
  const cellLocator = (cellId: string) => tableLocator.locator(`[data-cell-id="${cellId}"]`);
  const drag = async (from: { x: number; y: number }, to: { x: number; y: number }) => {
    await page.mouse.move(from.x, from.y);
    await page.mouse.down();
    await page.mouse.move(to.x, to.y, { steps: 8 });
    await page.mouse.up();
  };
  // セル上は範囲選択、外枠の外側は表全体の移動。
  const frameBefore = (await state()).frame;
  const handle = await page.locator('[data-table-edge="top"]').boundingBox();
  assert.ok(handle);
  await page.keyboard.down("Alt");
  await drag({ x: handle.x + 20, y: handle.y + 3 }, { x: handle.x + 60, y: handle.y + 33 });
  await page.keyboard.up("Alt");
  assert.equal((await state()).frame.x, frameBefore.x + 40 * 12700);
  assert.equal((await state()).frame.y, frameBefore.y + 30 * 12700);
  await clickEditorButton(page, "元に戻す");
  assert.deepEqual((await state()).frame, frameBefore);
  const firstBox = await cellLocator(first).boundingBox(),
    otherBox = await cellLocator(other).boundingBox();
  assert.ok(firstBox && otherBox);
  await drag({ x: firstBox.x + 20, y: firstBox.y + 20 }, { x: otherBox.x + 20, y: otherBox.y + 20 });
  assert.equal(await tableLocator.locator("[data-cell-selected]").count(), 4);
  assert.deepEqual((await state()).frame, frameBefore);
  await setEditorProperty(page, "セルの塗りの色", "#efcdef");
  table = await state();
  for (const cell of table.cells) {
    const selected = cell.row < 2 && cell.column < 2;
    assert.deepEqual(
      cell.fill,
      selected ? { kind: "solid", color: { kind: "rgb", value: "EFCDEF" } } : initialTable.cells.find((c) => c.id === cell.id)!.fill,
    );
    if (selected) assert.equal(await cellLocator(cell.id).evaluate((node) => getComputedStyle(node).backgroundColor), "rgb(239, 205, 239)");
  }
  await clickEditorButton(page, "元に戻す");
  assert.deepEqual(
    (await state()).cells.map((c) => c.fill),
    initialTable.cells.map((c) => c.fill),
  );
  await setEditorProperty(page, "文字の大きさ(pt)", "20");
  assert.ok((await state()).cells.every((c) => c.text.paragraphs[0]!.endStyle.size === (c.row < 2 && c.column < 2 ? 2000 : 1800)));
  await clickEditorButton(page, "元に戻す");
  console.log("新規表を挿入");
  await cellLocator(first).dblclick();
  await page.waitForSelector('[contenteditable="true"]');
  console.log("セル編集を開始");
  const cdp = await page.context().newCDPSession(page);
  await cdp.send("Input.imeSetComposition", { text: "にほんご", selectionStart: 4, selectionEnd: 4 });
  await cdp.send("Input.insertText", { text: "日本語" });
  await page.waitForFunction((id) => {
    const table = window.playground.canvas.editor.deck.slides.flatMap((s) => s.elements).find((el) => el.id === id) as TableElement;
    return table.cells[0]!.text.paragraphs[0]!.inlines.some((i) => i.type === "text" && i.text === "日本語");
  }, id);
  await page.keyboard.press("Enter");
  await page.keyboard.insertText("次の段落");
  await page.keyboard.press("Escape");
  assert.ok(
    (await state()).cells[0]!.text.paragraphs.every((p) => p.inlines.every((run) => run.style.bold)),
    "ヘッダーの入力・改行で太字を維持",
  );
  await cellLocator(first).click();
  const start = await cellLocator(first).boundingBox(),
    end = await cellLocator(other).boundingBox();
  assert.ok(start && end);
  await drag({ x: start.x + 15, y: start.y + 15 }, { x: end.x + 15, y: end.y + 15 });
  assert.equal(await tableLocator.locator("[data-cell-selected]").count(), 4);
  await clickEditorButton(page, "セルを結合");
  table = await state();
  assert.equal(table.cells.length, 6);
  assert.equal(table.cells[0]!.rowSpan, 2);
  assert.equal(table.cells[0]!.columnSpan, 2);
  assert.equal(table.cells[0]!.text.paragraphs.length, 2);
  // 途中で交差する結合セルを部分的に切らず、長方形全体を選択する。
  const upperRight = table.cells.find((c) => c.row === 0 && c.column === 2)!;
  const lowerMiddle = table.cells.find((c) => c.row === 2 && c.column === 1)!;
  const upperBox = await cellLocator(upperRight.id).boundingBox(),
    lowerBox = await cellLocator(lowerMiddle.id).boundingBox();
  assert.ok(upperBox && lowerBox);
  await drag({ x: upperBox.x + 15, y: upperBox.y + 15 }, { x: lowerBox.x + 15, y: lowerBox.y + 15 });
  assert.equal(await tableLocator.locator("[data-cell-selected]").count(), 6);
  await cellLocator(first).click();
  // 結合で消えた選択終点は残さず、続けて解除できる。
  await clickEditorButton(page, "結合を解除");
  assert.equal((await state()).cells.length, 9);
  await clickEditorButton(page, "元に戻す");
  assert.equal((await state()).cells.length, 6);
  await cellLocator(first).click();
  // The merged cell covers two rows, so two are added.
  await clickTableAction(page, "2行を下に追加");
  assert.equal((await state()).rows.length, 5);
  await cellLocator(upperRight.id).click();
  await clickTableAction(page, "列を削除");
  assert.equal((await state()).columns.length, 2);
  await cellLocator(first).click();
  await setEditorProperty(page, "列の幅(cm)", "5");
  await setEditorProperty(page, "行の高さ(cm)", "2");
  assert.equal((await state()).columns.map((c) => c.width)[0], 1800000);
  assert.equal((await state()).rows.map((r) => r.height)[0], 720000);
  await setEditorProperty(page, "セルの塗りの色", "#abcdef");
  assert.deepEqual((await state()).cells[0]!.fill, { kind: "solid", color: { kind: "rgb", value: "ABCDEF" } });
  await setEditorProperty(page, "文字の大きさ(pt)", "16");
  await openSection(page, "paragraph");
  await page.locator('.pg-properties [data-section="paragraph"]').getByRole("radio", { name: "上下の中央", exact: true }).click();
  table = await state();
  assert.equal(table.cells[0]!.text.anchor, "middle");
  assert.equal(table.cells[0]!.text.paragraphs[0]!.inlines[0]!.style.size, 1600);
  const before = JSON.stringify(table);
  assert.ok(
    await page.evaluate(async () => {
      const pg = window.playground;
      const before = JSON.stringify(pg.canvas.editor.deck);
      await pg.open(pg.save());
      return JSON.stringify(pg.canvas.editor.deck) === before;
    }),
  );
  assert.equal(JSON.stringify(await state()), before);
  const download = page.waitForEvent("download");
  await clickEditorButton(page, "PowerPoint（.pptx）");
  const parts = unzipSync(readFileSync((await (await download).path())!));
  const xml = Object.entries(parts)
    .filter(([name]) => /^ppt\/slides\/slide\d+\.xml$/.test(name))
    .map(([, data]) => strFromU8(data))
    .join("");
  assert.ok(xml.includes("<a:tbl>") && xml.includes('vMerge="1"') && xml.includes('hMerge="1"') && xml.includes("日本語"));
  await page.screenshot({ path: "out/table-check.png", fullPage: true });
  console.log(
    "表: ドラッグ移動/範囲選択・範囲の背景色・結合領域の座標・セルIME入力・結合/解除・Undo・行列変更・寸法/書式・保存再読込・ネイティブPPTX出力が合格",
  );
  console.log("PowerPointでの確認用: out/tables.pptx");
});
