import assert from "node:assert/strict";
import {
  createEmptyDeck,
  createFrame,
  createSlide,
  createTable,
  type TableCell,
  type TableElement,
  TEXT_VERTICAL_MODES,
} from "@ptica/extension-office/model";
import { exportPptx, importPptx } from "../../fixtures/office-sdk.ts";
import { panelField, setEditorProperty, settled } from "../../playwright/editor-controls.ts";
import { measurementFonts, serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1500, height: 1000 }, launchOptions: measurementFonts });

test("vertical-cell-check", async ({ page }) => {
  const errors: string[] = [];
  page.on("pageerror", (error) => errors.push(error.message));
  await page.goto(serverURL("playground"));
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createTable("t", createFrame(900000, 900000, 6000000, 3600000), 2, 3)]));
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  const state = () => page.evaluate(() => window.playground.canvas.editor.deck);
  const table = async () => (await state()).slides[0]!.elements[0] as TableElement;
  const [first, second] = (await table()).cells as [TableCell, TableCell];
  const cell = async (id = first.id) => (await table()).cells.find((cell) => cell.id === id)!;
  const text = async () =>
    (await cell()).text.paragraphs.map((p) => p.inlines.map((inline) => (inline.type === "text" ? inline.text : "\n")).join(""));
  const node = page.locator(`.pg-canvas [data-cell-id="${first.id}"]`);
  const select = (...ids: [string, string]) =>
    page.evaluate(([anchor, focus]) => window.playground.canvas.selectCells({ tableId: "t", anchor, focus }), ids);

  await select(first.id, first.id);
  await setEditorProperty(page, "文字の向き", "eaVert");
  assert.equal((await cell()).text.vertical, "eaVert");
  assert.equal((await cell(second.id)).text.vertical, undefined);

  // Typing, moving the caret along the lines and across them, and pressing between two letters, as in a shape.
  await node.dblclick();
  await page.keyboard.insertText("甲乙丙");
  await page.keyboard.press("Enter");
  await page.keyboard.insertText("丁戊己");
  assert.deepEqual(await text(), ["甲乙丙", "丁戊己"]);
  await page.keyboard.press("ArrowUp");
  await page.keyboard.insertText("A");
  await page.keyboard.press("ArrowRight");
  await page.keyboard.insertText("B");
  assert.deepEqual(await text(), ["甲乙丙B", "丁戊A己"]);
  const boxes = await node.evaluate((cell) =>
    [...cell.querySelectorAll(".cx-p")].map((p) => {
      const { x, y, width, height } = p.getBoundingClientRect();
      return { x, y, width, height };
    }),
  );
  assert.ok(boxes[0]!.x > boxes[1]!.x, "The second paragraph is at the left of the first.");
  const glyph = await node.evaluate((cell) => {
    const run = cell.querySelector(".cx-p .cx-run")!;
    const texts = document.createTreeWalker(run, NodeFilter.SHOW_TEXT);
    const range = document.createRange();
    const node = texts.nextNode()!;
    const start = node.textContent!.indexOf("乙");
    range.setStart(node, start);
    range.setEnd(node, start + 1);
    const { x, y, width, height } = range.getBoundingClientRect();
    return { x: x + width / 2, y: y + height * 0.1, width, height };
  });
  const seen = () =>
    node.evaluate((cell, { x, y }) => {
      const at = (caret: { node: Node | null; offset: number }) => `${caret.node?.textContent}@${caret.offset}`;
      const hit = document.caretPositionFromPoint(x, y);
      const selection = getSelection()!;
      const letters: string[] = [];
      const texts = document.createTreeWalker(cell, NodeFilter.SHOW_TEXT);
      for (let node = texts.nextNode(); node; node = texts.nextNode())
        for (let i = 0; i < node.textContent!.length; i++) {
          const range = document.createRange();
          range.setStart(node, i);
          range.setEnd(node, i + 1);
          const r = range.getBoundingClientRect();
          letters.push(`${node.textContent![i]} ${[r.x, r.y, r.width, r.height].map((v) => v.toFixed(1)).join()}`);
        }
      return JSON.stringify({
        point: [x, y],
        element: document.elementFromPoint(x, y)?.className,
        hit: hit && at({ node: hit.offsetNode, offset: hit.offset }),
        caret: at({ node: selection.focusNode, offset: selection.focusOffset }),
        letters,
      });
    }, glyph);
  const pressing = await seen();
  await page.mouse.click(glyph.x, glyph.y);
  const pressed = await seen();
  await page.keyboard.insertText("C");
  assert.deepEqual(await text(), ["甲C乙丙B", "丁戊A己"], `The press between two letters:\n${pressing}\n${pressed}`);
  for (let undone = 0; undone < 20 && (await text()).join("") !== ""; undone++) await page.keyboard.press("Control+z");
  assert.deepEqual(await text(), [""]);
  assert.equal((await cell()).text.vertical, "eaVert");
  await page.keyboard.insertText("縦書き");
  await page.keyboard.press("Escape");

  // The insets of the selected cells, one of which has other ones already.
  await select(second.id, second.id);
  await setEditorProperty(page, "横の余白(cm)", "0.5");
  await select(first.id, second.id);
  await settled(page);
  assert.equal(await (await panelField(page, "横の余白(cm)")).getAttribute("placeholder"), "混在");
  const before = await state();
  await setEditorProperty(page, "縦の余白(cm)", "0.3");
  const insets = async () => [(await cell()).text.insets, (await cell(second.id)).text.insets];
  const { left, right } = first.text.insets;
  assert.deepEqual(await insets(), [
    { left, top: 108000, right, bottom: 108000 },
    { left: 180000, top: 108000, right: 180000, bottom: 108000 },
  ]);
  const drawn = await node.evaluate((cell) => {
    const { top, height } = cell.getBoundingClientRect();
    return { inset: cell.querySelector(".cx-p")!.getBoundingClientRect().top - top, height };
  });
  const expected = (108000 / (await table()).rows[0]!.height) * drawn.height;
  assert.ok(Math.abs(drawn.inset - expected) < 1, `The text starts at the new inset: ${drawn.inset} instead of ${expected}`);
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.deepEqual(await state(), before);
  await page.getByRole("button", { name: "やり直す", exact: true }).click();

  const { deck: imported, diagnostics } = importPptx((await exportPptx(await state())).data);
  assert.deepEqual(diagnostics, []);
  const cells = (imported.slides[0]!.elements[0] as TableElement).cells;
  assert.deepEqual(
    cells.map(({ text }) => [text.vertical, text.insets]),
    (await table()).cells.map(({ text }) => [text.vertical, text.insets]),
  );
  assert.deepEqual(errors, []);
});

test("keeps vertical lines in their cell at each zoom", async ({ page }) => {
  await page.goto(serverURL("playground"));
  const deck = createEmptyDeck();
  const modes = TEXT_VERTICAL_MODES.filter((mode) => mode !== "horz");
  const table = createTable("t", createFrame(400000, 400000, 1700000 * modes.length, 1000000), 1, modes.length);
  for (const [i, vertical] of modes.entries()) table.cells[i]!.text.vertical = vertical;
  deck.slides.push(createSlide("s", [table]));
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  const outside = () =>
    page.locator(".pg-canvas [data-cell-id]").evaluateAll((cells) =>
      cells.flatMap((cell) => {
        const box = cell.getBoundingClientRect();
        const text = cell.querySelector(".cx-p")!.getBoundingClientRect();
        return text.left < box.left || text.right > box.right || text.bottom > box.bottom ? [box.width - text.width] : [];
      }),
    );
  const zooms = [0.4, 0.76, 1.15];
  // The row grows while a person types.
  for (const [i, { id }] of table.cells.entries()) {
    await page.locator(`.pg-canvas [data-cell-id="${id}"]`).dblclick();
    for (const zoom of i ? [] : zooms) {
      await page.evaluate((zoom) => window.playground.canvas.view.setZoom(zoom), zoom);
      await page.keyboard.insertText("四半期の計画を立てる");
      await settled(page);
      assert.deepEqual(await outside(), [], `At ${zoom}`);
    }
    if (i) await page.keyboard.insertText("四半期の計画を立てる");
  }
  await page.getByRole("button", { name: "高さを中身に合わせる", exact: true }).click();
  for (const zoom of zooms) {
    await page.evaluate((zoom) => window.playground.canvas.view.setZoom(zoom), zoom);
    await settled(page);
    assert.deepEqual(await outside(), [], `At ${zoom}`);
  }
});
