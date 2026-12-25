import assert from "node:assert/strict";
import { chartFromTsv } from "@ptica/drawingml/chart";
import { createChart } from "@ptica/extension-chart";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextRun,
} from "@ptica/extension-office/model";
import type { Page } from "playwright";
import { expect } from "playwright/test";
import { settled } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

const CM = 360000;

/** Everything that the live region said since. */
async function listen(page: Page): Promise<() => Promise<string[]>> {
  await page.evaluate(() => {
    const region = document.querySelector(".pg-spoken")!;
    const said: string[] = [];
    new MutationObserver(() => region.textContent && said.push(region.textContent)).observe(region, { childList: true });
    Object.assign(window, { said });
  });
  return async () => {
    // Longer than the words wait.
    await page.waitForTimeout(150);
    return page.evaluate(() => (window as unknown as { said: string[] }).said.splice(0));
  };
}

async function open(page: Page): Promise<void> {
  await page.goto(serverURL("playground"));
  const deck = createEmptyDeck();
  const shape = (id: string, x: number, words?: string) =>
    createShape(id, "rect", createFrame(x * CM, 5 * CM, 4 * CM, 3 * CM), {
      ...(words && { text: createTextBody([createParagraph([createTextRun(words)])]) }),
    });
  deck.slides = [
    createSlide("s", [
      shape("a", 2, "重点施策"),
      shape("b", 12),
      createChart("chart", createFrame(18 * CM, 5 * CM, 8 * CM, 6 * CM), chartFromTsv("項目\t売上\nA\t10\nB\t20", "bar", "四半期の売上")),
    ]),
  ];
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  await settled(page);
}

test("speech-check", async ({ page }) => {
  await open(page);
  // The elements in the tree that a screen reader walks.
  await expect(page.locator(".pg-canvas")).toMatchAriaSnapshot(`
    - application "スライド編集領域":
      - img "図形、重点施策、1個目、全部で3個"
      - img "図形、2個目、全部で3個"
      - img "グラフ、四半期の売上、3個目、全部で3個"
  `);

  const said = await listen(page);
  await page.locator(".pg-canvas").focus();
  assert.deepEqual(await said(), ["スライド1、全部で1枚、中に3個"]);
  await page.keyboard.press("Tab");
  assert.deepEqual(await said(), ["図形、重点施策、1個目、全部で3個"]);
  await page.keyboard.press("Enter");
  assert.deepEqual(await said(), ["文字を編集中"]);
  await expect(page.getByRole("textbox", { name: "文字", exact: true })).toBeFocused();
  await page.keyboard.type("を決める");
  assert.deepEqual(await said(), []);
  await page.keyboard.press("Escape");
  assert.deepEqual(await said(), ["図形、重点施策を決める、1個目、全部で3個"]);

  // A held key moves the shape many times, and the place is said once, at the end.
  const { version } = await page.evaluate(() => ({ version: window.playground.canvas.editor.version }));
  for (let i = 0; i < 20; i++) {
    await page.keyboard.down("ArrowDown");
    await page.waitForTimeout(20);
  }
  assert.ok((await page.evaluate(() => window.playground.canvas.editor.version)) >= version + 20);
  assert.deepEqual(await said(), []);
  await page.keyboard.up("ArrowDown");
  const [place, ...more] = await said();
  assert.match(place!, /^左から2\.0cm、上から5\.\dcm$/);
  assert.deepEqual(more, []);
});

test("speech-check: a drag says the end of it once", async ({ page }) => {
  await open(page);
  const said = await listen(page);
  await page.locator(".pg-canvas").focus();
  await said();
  const box = (await page.locator('.pg-canvas [data-element-id="b"]').first().boundingBox())!;
  const [x, y] = [box.x + box.width / 2, box.y + box.height / 2];
  await page.mouse.move(x, y);
  await page.mouse.down();
  await page.waitForTimeout(100);
  await page.mouse.move(x, y + 60, { steps: 12 });
  assert.deepEqual(await said(), []);
  await page.mouse.up();
  const [words, ...more] = await said();
  assert.match(words!, /^図形、2個目、全部で3個。左から\d+\.\dcm、上から\d+\.\dcm$/);
  assert.deepEqual(more, []);
});

test("speech-check: a menu and a tool of the bubble say what they did on the slide", async ({ page }) => {
  await open(page);
  const said = await listen(page);
  await page.locator(".pg-canvas").focus();
  await page.keyboard.press("Tab");
  await said();
  await page.keyboard.press("Shift+F10");
  await page.getByRole("menuitem", { name: "複製" }).focus();
  await page.keyboard.press("Enter");
  assert.deepEqual(await said(), ["図形、重点施策、4個目、全部で4個"]);
  // The panel tells its own values, and what is selected is said once the person comes back to the slide.
  await page.keyboard.press("F6");
  await page.evaluate(() => window.playground.canvas.select(["b"]));
  assert.deepEqual(await said(), []);
  await page.keyboard.press("Shift+F6");
  assert.deepEqual(await said(), ["図形、2個目、全部で4個"]);
});
