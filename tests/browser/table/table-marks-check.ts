// The marks of a selected table: its borders, which fit a row or a column to its content with a double click.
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

/** Presses a border twice, away from where it crosses the others. */
const pressTwice = (page: Page, border: string) =>
  page
    .locator(`[data-table-border="${border}"]`)
    .first()
    .dblclick({ position: border.startsWith("column") ? { x: 3, y: 12 } : { x: 12, y: 3 } });

test("fits a column and a row to their content with a double click on the border", async ({ page }) => {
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
  assert.equal(await lines(page, 2, 0), 2);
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
