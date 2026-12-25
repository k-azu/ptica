import assert from "node:assert/strict";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
} from "@ptica/extension-office/model";
import type { Page } from "playwright";
import { expect } from "playwright/test";
import { measurementFonts, serverURL, test } from "../../playwright/fixtures.ts";

test.use({ launchOptions: measurementFonts });

/** Six slides, of which the agent changes the second and the fourth. */
async function open(page: Page, size: { width: number; height: number }): Promise<void> {
  await page.setViewportSize(size);
  await page.goto(serverURL("playground"));
  const deck = createEmptyDeck();
  const text = (id: string, value: string) =>
    createTextBox(id, createFrame(700000, 500000, 6000000, 800000), createTextBody([createParagraph([createTextRun(value)])]));
  deck.slides = [1, 2, 3, 4, 5, 6].map((n) => createSlide(`s${n}`, [text(`t${n}`, `${n}枚目`)]));
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
}
async function review(page: Page): Promise<void> {
  await page.evaluate(async () => {
    const { canvas, callTool } = window.playground;
    const edits = [2, 4].map((n) => ({ type: "setPlainText", elementId: `t${n}`, text: `直した${n}枚目` }));
    await callTool("edit_deck", { baseVersion: canvas.editor.version, title: "直す", edits });
  });
  await page.locator(".pg-notice").getByRole("button", { name: "確認する" }).click();
  await page.locator(".pg-compare-card").nth(1).waitFor();
}
const slideInList = (page: Page, n: number) => page.locator(`.pg-thumb[data-slide-id="s${n}"]`);
const edited = (page: Page) => page.evaluate(() => window.playground.canvas.state.slideId);
const comparison = (page: Page) => page.locator(".pg-compare-pane");

for (const [width, height] of [
  [1280, 800],
  [760, 700],
  [320, 700],
] as const)
  test(`the closed slide list opens beside a comparison and leads back to editing, ${width}px wide`, async ({ page }) => {
    await open(page, { width, height });
    const toggle = page.locator(".pg-slides-toggle");
    if ((await toggle.getAttribute("aria-expanded")) === "true") await toggle.click();
    await review(page);
    assert.equal(await slideInList(page, 1).isVisible(), false);
    await page.locator(".pg-compare-open").nth(1).click();
    await toggle.click();
    // A slide that the change holds stays large, and another one is edited.
    await slideInList(page, 4).click();
    await expect(page.locator(".pg-way-back h3")).toHaveText("スライド4");
    await slideInList(page, 5).click();
    await expect(comparison(page)).toBeHidden();
    assert.equal(await edited(page), "s5");
    await expect(page.locator(".pg-way-back")).toBeHidden();
  });

// The slides of a comparison follow the width that the slide list leaves them.
test("review-check", async ({ page }) => {
  await open(page, { width: 1280, height: 800 });
  await page.locator(".pg-slides-toggle").click();
  await review(page);
  await page.locator(".pg-slides-toggle").click();
  await expect(slideInList(page, 1)).toBeVisible();
  await expect
    .poll(() =>
      page.locator(".pg-compare-list").evaluate((list) => {
        const right = Math.max(...[...list.querySelectorAll(".pg-compare-open")].map((node) => node.getBoundingClientRect().right));
        return [list.scrollWidth - list.clientWidth, right <= list.getBoundingClientRect().right - 16];
      }),
    )
    .toEqual([0, true]);
});

for (const touch of [false, true])
  test.describe(`the slide that is large in a small window, ${touch ? "a finger" : "a mouse"}`, () => {
    test.use({ hasTouch: touch, isMobile: touch });
    test("has its whole name, also with a long number and as a new slide", async ({ page }) => {
      await open(page, { width: 320, height: 700 });
      await page.evaluate(async () => {
        const { canvas, callTool } = window.playground;
        const edits = Array.from({ length: 8 }, (_, i) => ({ type: "addSlide", id: `new${i}` }));
        await callTool("edit_deck", { baseVersion: canvas.editor.version, title: "増やす", edits });
      });
      await page.locator(".pg-notice").getByRole("button", { name: "確認する" }).click();
      await page.locator('.pg-compare-open:enabled[data-focus*="new7"]').click();
      const name = page.locator(".pg-way-back h3");
      await expect(name).toHaveText("スライド14（追加）");
      // The letters are wider in some fonts, which the size stands for.
      for (const size of [13, 15]) {
        await name.evaluate((name, size) => (name.style.fontSize = `${size}px`), size);
        const over = await page.locator(".pg-way-back").evaluate((bar) => {
          const text = document.createRange();
          text.selectNodeContents(bar.querySelector("h3")!);
          const lines = [...text.getClientRects()];
          const [back, previous] = [...bar.querySelectorAll(".pg-way-back-what svg")].map((icon) => icon.getBoundingClientRect());
          return {
            icons: lines.some(({ left, right }) => left < back!.right || right > previous!.left),
            bar: lines.some(({ top, bottom }) => top < bar.getBoundingClientRect().top || bottom > bar.getBoundingClientRect().bottom),
          };
        });
        assert.deepEqual(over, { icons: false, bar: false }, `letters of ${size}px`);
      }
      await page.locator(".pg-compare-back").click({ position: { x: 24, y: 14 } });
      await expect(page.locator(".pg-compare-card").first()).toBeVisible();
    });
  });
