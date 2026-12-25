// The marks of a selected table: its borders, which fit a row or a column to its content with a double click, the bands
// that select rows and columns, and the signs between them that add one.
import assert from "node:assert/strict";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTable,
  createTextRun,
  type TableElement,
} from "@ptica/extension-office/model";
import type { Page } from "playwright";
import { expect } from "playwright/test";
import { measurementFonts, serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1600, height: 1000 }, launchOptions: measurementFonts });

const CM = 360000;

/** Opens a slide with a table of 4 rows and 3 columns, 4 cm wide each, with texts by row and column. */
async function openTable(
  page: Page,
  texts: Readonly<Record<string, string>> = {},
  change: (table: TableElement) => TableElement = (t) => t,
) {
  const table = createTable("t", createFrame(6 * CM, 5 * CM, 12 * CM, 6 * CM), 4, 3);
  const cells = table.cells.map((cell) => {
    const text = texts[`${cell.row},${cell.column}`];
    return text ? { ...cell, text: { ...cell.text, paragraphs: [createParagraph([createTextRun(text)])] } } : cell;
  });
  const deck = createEmptyDeck();
  deck.slides = [createSlide("s", [change({ ...table, cells })])];
  page.setDefaultTimeout(15000);
  await page.goto(serverURL("playground"));
  await page.evaluate(async (deck) => {
    window.playground.replaceDocument(deck, {});
    window.playground.canvas.select(["t"]);
    await document.fonts.ready;
  }, deck);
}
const table = (page: Page) => page.evaluate(() => window.playground.canvas.editor.deck.slides[0]!.elements[0] as TableElement);
const widths = async (page: Page) => (await table(page)).columns.map(({ width }) => width);
const heights = async (page: Page) => (await table(page)).rows.map(({ height }) => height);
/** How many lines the text of the cell at a place takes. */
const lines = (page: Page, row: number, column: number) =>
  page.evaluate(
    ([row, column]) => {
      const { cells } = window.playground.canvas.editor.deck.slides[0]!.elements[0] as TableElement;
      const id = cells.find((cell) => cell.row === row && cell.column === column)!.id;
      const range = document.createRange();
      range.selectNodeContents(document.querySelector(`.pg-canvas [data-cell-id="${id}"] .cx-lines`)!);
      return new Set([...range.getClientRects()].filter(({ width }) => width > 0).map(({ top }) => Math.round(top))).size;
    },
    [row, column] as const,
  );

/** The size of a cell on the screen and of the letters in it. */
const seen = (page: Page, row: number, column: number) =>
  page.evaluate(
    ([row, column]) => {
      const { cells, columns } = window.playground.canvas.editor.deck.slides[0]!.elements[0] as TableElement;
      const id = cells.find((cell) => cell.row === row && cell.column === column)!.id;
      const cell = document.querySelector(`.pg-canvas [data-cell-id="${id}"]`)!;
      const texts = document.createTreeWalker(cell.querySelector(".cx-lines")!, NodeFilter.SHOW_TEXT);
      const letters: string[] = [];
      for (let node = texts.nextNode(); node; node = texts.nextNode())
        for (let i = 0; i < node.textContent!.length; i++) {
          const range = document.createRange();
          range.setStart(node, i);
          range.setEnd(node, i + 1);
          const { x, y, width } = range.getBoundingClientRect();
          letters.push(`${node.textContent![i]} ${[x, y, width].map((v) => v.toFixed(2)).join()}`);
        }
      const { x, width } = cell.getBoundingClientRect();
      return JSON.stringify({ zoom: window.playground.canvas.view.zoom, column: columns[column]!.width, x, width, letters });
    },
    [row, column] as const,
  );

/** Presses a border twice, away from where it crosses the others. */
const pressTwice = (page: Page, border: string) =>
  page
    .locator(`[data-table-border="${border}"]`)
    .first()
    .dblclick({ position: border.startsWith("column") ? { x: 3, y: 12 } : { x: 12, y: 3 } });

// A double click on a border fits a column or a row to its content.
test("table-marks-check", async ({ page }) => {
  await openTable(page, { "0,0": "四半期", "2,0": "長い見出しの文字", "0,1": "売上" });
  const before = await widths(page);
  assert.equal(await lines(page, 2, 0), 2);
  await pressTwice(page, "column:0");
  const [first, ...rest] = await widths(page);
  assert.ok(first! > before[0]!);
  assert.deepEqual(rest, before.slice(1));
  assert.equal(await lines(page, 2, 0), 1);
  // It is the least width: a little less wraps the text again. The rows keep their heights.
  await page.keyboard.press("Control+z");
  assert.deepEqual(await widths(page), before);
  await page.evaluate(
    (width) => {
      const { canvas } = window.playground;
      const { columns } = canvas.editor.deck.slides[0]!.elements[0] as TableElement;
      canvas.execute([{ type: "setTableAxisSize", elementId: "t", axis: "column", axisId: columns[0]!.id, size: width }]);
    },
    first! - CM / 10,
  );
  assert.equal(await lines(page, 2, 0), 2, await seen(page, 2, 0));
  const tall = await heights(page);
  await pressTwice(page, "column:0");
  assert.equal((await widths(page))[0], first);
  assert.deepEqual(await heights(page), tall);

  // The row gives back the height that the second line took, and the other rows stay.
  await pressTwice(page, "row:2");
  const fitted = await heights(page);
  assert.ok(fitted[2]! < tall[2]!);
  assert.deepEqual(fitted.toSpliced(2, 1), tall.toSpliced(2, 1));
  // A wide column gets narrow, and an empty one stays.
  await pressTwice(page, "column:1");
  assert.ok((await widths(page))[1]! < before[1]!);
  await pressTwice(page, "column:2");
  assert.equal((await widths(page))[2], before[2]);
});

test("keeps a fitted column on the slide, and gives a merged cell what the other columns leave", async ({ page }) => {
  await openTable(page, { "0,0": "とても長い文章です。".repeat(12) });
  await pressTwice(page, "column:0");
  const { frame } = await table(page);
  assert.equal(frame.x + frame.cx, await page.evaluate(() => window.playground.canvas.editor.deck.slideSize.cx));

  await openTable(page, { "0,0": "またがる長い見出し", "1,1": "短い" }, (table) => ({
    ...table,
    cells: table.cells.flatMap((cell) =>
      cell.row > 0 ? [cell] : cell.column === 0 ? [{ ...cell, columnSpan: 2 }] : cell.column === 1 ? [] : [cell],
    ),
  }));
  const before = await widths(page);
  assert.equal(await lines(page, 0, 0), 1);
  await pressTwice(page, "column:1");
  const after = await widths(page);
  assert.ok(after[1]! < before[1]!);
  // The merged cell still shows its text on one line, on the first column and the fitted one.
  assert.deepEqual([after[0], await lines(page, 0, 0)], [before[0], 1]);

  // Vertical text wraps at the height of its row, and the column takes the width of its lines.
  await openTable(page, { "0,0": "縦書" }, (table) => ({
    ...table,
    cells: table.cells.map((cell) => (cell.row || cell.column ? cell : { ...cell, text: { ...cell.text, vertical: "eaVert" as const } })),
  }));
  await pressTwice(page, "column:0");
  const [vertical] = await widths(page);
  assert.ok(vertical! > 0.5 * CM && vertical! < 3 * CM, `${vertical} is the width of two lines`);
});

/** The selected cells as their first and last row and column, which the canvas highlights. */
const selected = (page: Page) =>
  page.evaluate(() => {
    const { canvas } = window.playground;
    const range = canvas.tables.range(canvas.editor.deck.slides[0]!.elements[0] as TableElement);
    return range && [range.row, range.column, range.row + range.rowSpan - 1, range.column + range.columnSpan - 1];
  });
const band = (page: Page, axis: "row" | "column", index: number) =>
  page.locator(`.pg-table-band[data-axis="${axis}"][data-index="${index}"]`);
const bandsSelected = (page: Page) =>
  page
    .locator(".pg-table-band[data-selected]")
    .evaluateAll((nodes) => nodes.map((node) => (node as HTMLElement).dataset).map(({ axis, index }) => `${axis} ${index}`));

test("selects rows and columns with their bands, also through a merged cell", async ({ page }) => {
  // The merged cell covers the second and the third row in the first column.
  await openTable(page, {}, (table) => ({
    ...table,
    cells: table.cells.flatMap((cell) =>
      cell.column ? [cell] : cell.row === 1 ? [{ ...cell, rowSpan: 2 }] : cell.row === 2 ? [] : [cell],
    ),
  }));
  await expect(page.locator(".pg-table-band")).toHaveCount(7);
  assert.deepEqual(await bandsSelected(page), []);
  await band(page, "column", 1).click();
  assert.deepEqual([await selected(page), await bandsSelected(page)], [[0, 1, 3, 1], ["column 1"]]);
  await band(page, "row", 0).click();
  assert.deepEqual([await selected(page), await bandsSelected(page)], [[0, 0, 0, 2], ["row 0"]]);
  await band(page, "row", 1).click({ modifiers: ["Shift"] });
  assert.deepEqual(
    [await selected(page), await bandsSelected(page)],
    [
      [0, 0, 2, 2],
      ["row 0", "row 1", "row 2"],
    ],
  );
  await band(page, "row", 2).click();
  assert.deepEqual(await selected(page), [1, 0, 2, 2]);

  // A drag selects as far as the pointer goes, also off the bands, and the menu says how many there are.
  const from = (await band(page, "row", 3).boundingBox())!,
    to = (await band(page, "row", 1).boundingBox())!;
  await page.mouse.move(from.x + 5, from.y + from.height / 2);
  await page.mouse.down();
  await page.mouse.move(from.x + 60, to.y + to.height / 2, { steps: 4 });
  assert.deepEqual(await selected(page), [1, 0, 3, 2]);
  await page.mouse.up();
  await band(page, "row", 2).click({ button: "right" });
  assert.deepEqual(await selected(page), [1, 0, 3, 2]);
  await page.getByRole("menuitem", { name: "3行を削除", exact: true }).click();
  assert.equal((await heights(page)).length, 1);
  await page.keyboard.press("Control+z");
  await band(page, "column", 2).click({ button: "right" });
  assert.deepEqual(await selected(page), [0, 2, 3, 2]);
  await page.keyboard.press("Escape");

  // A press on a band is one outside the text of a cell. A table alone has bands.
  await page.locator(".pg-canvas [data-cell-id]").last().dblclick();
  await page.keyboard.insertText("打った文字");
  await band(page, "row", 0).click();
  assert.deepEqual([await page.locator('[contenteditable="true"]').count(), await selected(page)], [0, [0, 0, 0, 2]]);
  assert.match(JSON.stringify(await table(page)), /打った文字/);
  await page.evaluate(() => window.playground.canvas.select([]));
  await expect(page.locator(".pg-table-bands")).toHaveCount(0);
});

test("adds a row or a column where the sign between the bands is", async ({ page }) => {
  await openTable(page);
  const add = (axis: string, index: number) => page.locator(`.pg-table-add[data-axis="${axis}"][data-index="${index}"]`);
  const shown = () =>
    page
      .locator(".pg-table-add > span")
      .evaluateAll((nodes) => nodes.filter((node) => getComputedStyle(node).visibility === "visible").length);
  const ids = async () => (await table(page)).rows.map(({ id }) => id);
  const before = await ids();
  assert.equal(await shown(), 0);
  await add("row", 2).hover();
  assert.equal(await shown(), 1);
  await add("row", 2).click();
  const after = await ids();
  assert.deepEqual([after.length, after.toSpliced(2, 1)], [5, before]);
  await add("row", 5).click();
  assert.deepEqual((await ids()).slice(0, 5), after);
  await add("column", 0).click();
  assert.equal((await widths(page)).length, 4);
  for (const _ of [1, 2, 3]) await page.keyboard.press("Control+z");
  assert.deepEqual([await ids(), (await widths(page)).length], [before, 3]);
});

test("keeps the bands at their size on the screen, outside the table and clear of the bubble", async ({ page }) => {
  await openTable(page);
  for (const zoom of [0.5, 1, 2]) {
    await page.evaluate((zoom) => window.playground.canvas.view.setZoom(zoom), zoom);
    const box = (await page.locator('.pg-canvas .cx-slide [data-element-id="t"]').first().boundingBox())!;
    const row = (await band(page, "row", 1).boundingBox())!,
      column = (await band(page, "column", 0).boundingBox())!;
    for (const [actual, wanted] of [
      [row.width, 10],
      [column.height, 10],
      [box.x - row.x, 16],
      [box.y - column.y, 16],
    ] as const)
      assert.ok(Math.abs(actual - wanted) < 0.6, `${actual} is not ${wanted} at a zoom of ${zoom}`);
  }
  await page.evaluate(() => window.playground.canvas.view.setZoom(1));
  const bubble = (await page.locator(".pg-bubble").boundingBox())!,
    column = (await band(page, "column", 1).boundingBox())!;
  assert.ok(bubble.y + bubble.height < column.y - 10 || bubble.y > column.y + 200, "the bubble leaves room for the sign");
});
