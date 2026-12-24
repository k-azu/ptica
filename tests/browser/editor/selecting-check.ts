import assert from "node:assert/strict";
import {
  createDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  points,
} from "@ptica/extension-office/model";
import type { Page } from "playwright";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1600, height: 1000 } });

const at = (x: number, y: number, w: number, h: number) => createFrame(points(x), points(y), points(w), points(h));
const text = (value: string) => createTextBody([createParagraph([createTextRun(value)])]);

async function open(page: Page, elements: ReturnType<typeof createSlide>["elements"]): Promise<void> {
  await page.goto(serverURL("playground"));
  const deck = createDeck();
  deck.slides.push(createSlide("s", elements));
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
}
const state = (page: Page) =>
  page.evaluate(() => {
    const { selection, cells, mode } = window.playground.canvas.state;
    return { selection, cells, mode: mode.kind, onSlide: document.activeElement?.classList.contains("pg-canvas") };
  });

test("selecting-check", async ({ page }) => {
  await test.step("walks over the slide with Tab and out of it", async () => {
    await open(page, [createShape("a", "rect", at(100, 100, 100, 60)), createTextBox("b", at(300, 100, 100, 60), text("本文"))]);
    await page.locator(".pg-canvas").focus();
    for (const id of ["a", "b"]) {
      await page.keyboard.press("Tab");
      assert.deepEqual(await state(page), { selection: [id], cells: null, mode: "select", onSlide: true });
    }
    await page.keyboard.press("Tab");
    assert.equal((await state(page)).onSlide, false, "The focus leaves the slide past the last element");
    await page.keyboard.press("Shift+Tab");
    assert.equal((await state(page)).onSlide, true, "and comes back");
    await page.keyboard.press("Shift+Tab");
    assert.deepEqual((await state(page)).selection, ["a"]);
    await page.keyboard.press("Shift+Tab");
    assert.equal((await state(page)).onSlide, false, "It leaves before the first element too");
  });

  await test.step("types into a cell that is selected, and goes back one step at a time", async () => {
    await open(page, [createTable("t", at(100, 100, 300, 120), 2, 2)]);
    const cells = await page.evaluate(() => {
      const table = window.playground.canvas.editor.deck.slides[0]!.elements[0]!;
      return table.type === "table" ? table.cells.map((cell) => cell.id) : [];
    });
    const box = (await page.locator(`.pg-canvas [data-cell-id="${cells[0]}"]`).boundingBox())!;
    await page.mouse.click(box.x + box.width / 2, box.y + box.height / 2);
    assert.equal((await state(page)).cells?.focus, cells[0]);
    await page.keyboard.press("ArrowRight");
    await page.keyboard.press("ArrowDown");
    assert.equal((await state(page)).cells?.focus, cells[3]);
    await page.keyboard.type("120");
    assert.equal((await state(page)).mode, "text");
    const written = await page.evaluate((id) => {
      const table = window.playground.canvas.editor.deck.slides[0]!.elements[0]!;
      const cell = table.type === "table" ? table.cells.find((c) => c.id === id) : undefined;
      return cell?.text.paragraphs.flatMap(({ inlines }) => inlines.map((inline) => (inline.type === "text" ? inline.text : ""))).join("");
    }, cells[3]!);
    assert.equal(written, "120");
    const steps = [];
    for (let i = 0; i < 3; i++) {
      await page.keyboard.press("Escape");
      const { mode, cells, selection } = await state(page);
      steps.push([mode, cells?.focus ?? null, selection.length]);
    }
    assert.deepEqual(steps, [
      ["select", cells[3], 1],
      ["select", null, 1],
      ["select", null, 0],
    ]);
  });
});
