import assert from "node:assert/strict";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
} from "@ptica/extension-office/model";
import type { Page } from "playwright";
import { expect } from "playwright/test";
import { panelToggle, resizeEditor, settled } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

const AREAS = {
  header: ".pg-header",
  list: ".pg-slide-panel",
  markers: ".pg-slide-markers",
  canvas: ".pg-workspace, .pg-way-back",
  panel: ".pg-inspector",
  footer: ".pg-footer",
};
/** The area that has the focus, where the focus shows. */
const area = (page: Page) =>
  page.evaluate((areas) => {
    const node = document.activeElement!;
    const [name = node.tagName] = Object.entries(areas).find(([, selector]) => node.closest(selector)) ?? [];
    return node.matches(":focus-visible") ? name : `${name}, not visible`;
  }, AREAS);
async function round(page: Page, key: string, count: number): Promise<string[]> {
  const areas: string[] = [];
  for (let i = 0; i < count; i++) {
    await page.keyboard.press(key);
    areas.push(await area(page));
  }
  return areas;
}

async function open(page: Page): Promise<void> {
  await page.goto(serverURL("playground"));
  const deck = createEmptyDeck();
  deck.slides = ["a", "b"].map((id) =>
    createSlide(id, [
      createTextBox(`${id}-text`, createFrame(0, 0, 3000000, 900000), createTextBody([createParagraph([createTextRun("文字")])])),
      createShape(`${id}-shape`, "rect", createFrame(4000000, 2000000, 2000000, 2000000)),
    ]),
  );
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  await settled(page);
  await page.locator(".pg-canvas").focus();
}

test("areas-check", async ({ page }) => {
  // F6 goes round the areas that are open, and back with Shift.
  await open(page);
  assert.deepEqual(await round(page, "F6", 6), ["panel", "footer", "header", "list", "canvas", "panel"]);
  assert.deepEqual(await round(page, "Shift+F6", 6), ["canvas", "list", "header", "footer", "panel", "canvas"]);

  // A closed list has its markers, and a closed panel is left out.
  await page.locator(".pg-slides-toggle").click();
  await panelToggle(page).click();
  await page.locator(".pg-canvas").focus();
  assert.deepEqual(await round(page, "F6", 4), ["footer", "header", "markers", "canvas"]);
});

test("areas-check: F6 leaves a field, a popover and the text that is edited", async ({ page }) => {
  await open(page);
  await page.evaluate(() => window.playground.canvas.select(["a-shape"]));
  await page.keyboard.press("Alt+F10");
  await page.keyboard.press("Enter");
  await expect(page.locator(".pg-popover")).toBeVisible();
  assert.deepEqual(await round(page, "F6", 1), ["panel"]);
  await expect(page.locator(".pg-popover")).toBeHidden();
  assert.deepEqual((await page.evaluate(() => window.playground.canvas.state.selection)).join(), "a-shape");
  await page.locator(".pg-inspector input").first().focus();
  assert.deepEqual(await round(page, "F6", 1), ["footer"]);

  await page.evaluate(() => window.playground.canvas.startEditing("a-text"));
  await page.keyboard.type("を足す");
  assert.deepEqual(await round(page, "F6", 1), ["panel"]);
  await page.keyboard.press("Shift+F6");
  await page.keyboard.type("！");
  await expect(page.locator('.pg-canvas [contenteditable="true"]')).toHaveText("文字を足す！");
});

test("areas-check: F6 reaches every area in a narrow window", async ({ page }) => {
  await open(page);
  await resizeEditor(page, 320, 700);
  await expect(page.locator(".pg-inspector")).toBeHidden();
  await page.locator(".pg-canvas").focus();
  assert.deepEqual(await round(page, "F6", 4), ["footer", "header", "markers", "canvas"]);
  await page.locator(".pg-slides-toggle").click();
  await page.locator(".pg-canvas").focus();
  assert.deepEqual(await round(page, "Shift+F6", 1), ["list"]);
});

test("areas-check: F6 reaches a comparison in the place of the canvas", async ({ page }) => {
  await open(page);
  await page.evaluate(async () => {
    const { canvas, callTool } = window.playground;
    const edits = [{ type: "setPlainText", elementId: "a-text", text: "直した文字" }];
    await callTool("edit_deck", { baseVersion: canvas.editor.version, title: "直す", edits });
  });
  await page.locator(".pg-notice").getByRole("button", { name: "確認する" }).click();
  await expect(page.locator(".pg-compare-pane")).toBeVisible();
  await page.locator(".pg-tab[aria-selected=true]").focus();
  assert.deepEqual(await round(page, "F6", 4), ["header", "list", "canvas", "panel"]);
  await page.keyboard.press("Shift+F6");
  await expect(page.locator(".pg-compare-pane :focus, .pg-way-back :focus")).toBeVisible();
});
