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
import { resizeEditor } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

const text = (value: string) => createTextBody([createParagraph([createTextRun(value)])]);

/** Three slides with one text box each. */
async function open(page: Page, width: number, height = 700): Promise<void> {
  await page.setViewportSize({ width, height });
  await page.goto(serverURL("playground"));
  const deck = createEmptyDeck();
  deck.slides = [1, 2, 3].map((n) =>
    createSlide(`s${n}`, [createTextBox(`t${n}`, createFrame(700000, 5500000, 6000000, 800000), text(`${n}枚目`))]),
  );
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
}

// A small editor shows the two versions of a slide below each other.
test("narrow-check", async ({ page }) => {
  await open(page, 320);
  await page.evaluate(async () => {
    const { canvas, callTool } = window.playground;
    const edits = [{ type: "setPlainText", elementId: "t2", text: "直した" }];
    await callTool("edit_deck", { baseVersion: canvas.editor.version, title: "直す", edits });
  });
  await page.locator(".pg-notice").getByRole("button", { name: "確認する" }).click();
  const slides = page.locator(".pg-compare-slide");
  await slides.nth(1).waitFor();
  const boxes = async () => {
    const list = (await page.locator(".pg-compare-list").boundingBox())!;
    const [before, now] = [(await slides.nth(0).boundingBox())!, (await slides.nth(1).boundingBox())!];
    return { list, before, now };
  };
  const narrow = await boxes();
  assert.ok(narrow.now.y >= narrow.before.y + narrow.before.height, "the new version is below the old one");
  assert.ok(narrow.before.width >= narrow.list.width - 48, `one version takes the width: ${JSON.stringify(narrow)}`);
  assert.equal(narrow.now.width, narrow.before.width);
  await resizeEditor(page, 1280, 800);
  await expect.poll(async () => (await boxes()).before.y - (await boxes()).now.y).toBe(0);
});
