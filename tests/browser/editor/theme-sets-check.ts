import assert from "node:assert/strict";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextRun,
} from "@ptica/extension-office/model";
import { expect } from "playwright/test";
import { panelField, settled } from "../../playwright/editor-controls.ts";
import { measurementFonts, serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1280, height: 800 }, launchOptions: measurementFonts });

test("theme-sets-check", async ({ page }) => {
  const errors: string[] = [];
  page.on("pageerror", (error) => errors.push(error.message));
  await page.goto(serverURL("playground"));
  const deck = createEmptyDeck();
  const text = createTextBody([createParagraph([createTextRun("四半期の計画")])]);
  deck.slides.push(createSlide("s", [createShape("shape", "rect", createFrame(1000000, 1000000, 5000000, 2000000), { text })]));
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  await page.locator('.pg-scope-bar button[data-scope="document"]').click();
  const shape = page.locator('.pg-canvas .cx-slide [data-element-id="shape"]');
  /** The colors and the fonts that the shape is drawn with. */
  const drawn = () =>
    shape.evaluate((node) => ({
      fills: [...node.querySelectorAll("path, rect")].map((part) => getComputedStyle(part).fill),
      font: getComputedStyle(node.querySelector(".cx-run")!).fontFamily,
    }));
  const theme = () => page.evaluate(() => window.playground.canvas.editor.deck.theme);
  const before = { drawn: await drawn(), theme: await theme() };
  assert.ok(before.drawn.fills.includes("rgb(21, 96, 130)"), `The shape has the first accent: ${before.drawn.fills}`);

  // With the mouse, and with the arrows from the set that holds.
  await (await panelField(page, "配色の組")).click();
  const list = page.getByRole("listbox", { name: "配色の組" });
  await expect(list.getByRole("option", { selected: true })).toHaveText("標準");
  await list.getByRole("option", { name: "赤", exact: true }).click();
  await settled(page);
  assert.ok((await drawn()).fills.includes("rgb(176, 58, 46)"));
  await (await panelField(page, "フォントの組")).focus();
  await page.keyboard.press("ArrowDown");
  await page.keyboard.press("ArrowDown");
  await page.keyboard.press("ArrowDown");
  await page.keyboard.press("Enter");
  await settled(page);
  const { fonts } = await theme();
  assert.deepEqual(fonts.minor, { latin: "メイリオ", eastAsian: "メイリオ" });
  assert.match((await drawn()).font, /メイリオ|Meiryo/);

  for (let undone = 0; undone < 2; undone++) await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.deepEqual({ drawn: await drawn(), theme: await theme() }, before);
  assert.deepEqual(errors, []);
});
