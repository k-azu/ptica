import assert from "node:assert/strict";
import { createDeck, createFrame, createGroup, createImage, createShape, createSlide, createTable } from "@ptica/extension-office/model";
import type { Page } from "playwright";
import { expect } from "playwright/test";
import { settled, takeTool } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

const group = () =>
  createGroup("group", [
    createTable("table", createFrame(1000000, 2500000, 4000000, 1600000), 2, 2),
    createShape("inside", "rect", createFrame(6000000, 2500000, 2000000, 800000)),
  ]);

/** What the person is in, from the outside in. */
const levels = (page: Page) =>
  page.evaluate(() => {
    const { design, selection, cells, mode } = window.playground.canvas.state;
    const composing = mode.kind === "text" && mode.composing;
    const shows = (selector: string) => document.querySelector(selector)?.checkVisibility() === true;
    return [
      design && "layout",
      selection.join(" "),
      cells && "cell",
      mode.kind !== "select" && mode.kind,
      shows(".pg-find") && "find",
      shows(".pg-popover") && "popover",
      composing && "composing",
    ]
      .filter(Boolean)
      .join(" > ");
  });
const stepBack = async (page: Page) => {
  await page.keyboard.press("Escape");
  await settled(page);
  return levels(page);
};

test("escape-check", async ({ page }) => {
  await page.goto(serverURL("playground"));
  const deck = createDeck();
  deck.slides = [createSlide("s", [group()])];
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  await settled(page);
  await page.locator(".pg-canvas").focus();
  // Down to the text of a cell in a group, with the keys alone.
  for (const [key, inside] of [
    ["Tab", "group"],
    ["Enter", "table"],
    ["Enter", "table > cell"],
    ["Enter", "table > cell > text"],
  ] as const) {
    await page.keyboard.press(key);
    expect(await levels(page)).toBe(inside);
  }
  await page.keyboard.type("売上");
  await page.keyboard.press("Control+f");
  await page.keyboard.type("売上");
  const text = page.locator('.pg-canvas [contenteditable="true"]');
  await text.focus();
  await page.keyboard.press("Control+a");
  await page.keyboard.press("Control+k");
  await expect(page.locator(".pg-popover")).toBeVisible();
  expect(await levels(page)).toBe("table > cell > text > find > popover");
  expect(await stepBack(page)).toBe("table > cell > text > find");
  await expect(text).toBeFocused();

  // The input method takes the first Escape, which ends what it composes.
  const cdp = await page.context().newCDPSession(page);
  await cdp.send("Input.imeSetComposition", { text: "り", selectionStart: 1, selectionEnd: 1 });
  expect(await levels(page)).toBe("table > cell > text > find > composing");
  await text.dispatchEvent("keydown", { key: "Escape", keyCode: 229, isComposing: true });
  await cdp.send("Input.imeSetComposition", { text: "", selectionStart: 0, selectionEnd: 0 });
  await expect.poll(() => levels(page)).toBe("table > cell > text > find");

  for (const left of ["table > cell > text", "table > cell", "table", "group", "", ""]) expect(await stepBack(page)).toBe(left);
  await expect(page.locator(".pg-canvas")).toBeFocused();
});

test("escape-check: the way back from a layout to the slides comes after everything in it", async ({ page }) => {
  await page.goto(serverURL("playground"));
  const deck = createDeck();
  const layout = deck.masterLayouts!.at(-1)!;
  layout.elements.push(group());
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  await page.evaluate((id) => window.playground.canvas.openDesign(id), layout.id);
  await settled(page);
  await page.locator(".pg-canvas").focus();
  await page.keyboard.press("Shift+Tab");
  for (let i = 0; i < 3; i++) await page.keyboard.press("Enter");
  expect(await levels(page)).toBe("layout > table > cell > text");
  for (const left of ["layout > table > cell", "layout > table", "layout > group", "layout", ""]) expect(await stepBack(page)).toBe(left);
});

test("escape-check: a search ends before cropping and before what is put on the slide, which give back the selection", async ({ page }) => {
  await page.goto(serverURL("playground"));
  const deck = createDeck();
  const pixel = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";
  deck.assets = [{ id: "pixel", kind: "image", uri: "asset:pixel", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 }];
  deck.slides = [createSlide("s", [createImage("image", "pixel", createFrame(4000000, 2000000, 3000000, 3000000))])];
  await page.evaluate(
    ({ deck, pixel }) => window.playground.replaceDocument(deck, { pixel: Uint8Array.from(atob(pixel), (c) => c.charCodeAt(0)) }),
    { deck, pixel },
  );
  await settled(page);
  await page.locator(".pg-canvas").focus();
  await page.keyboard.press("Tab");
  await page.keyboard.press("Enter");
  const frame = () => page.evaluate(() => window.playground.canvas.editor.deck.slides[0]!.elements[0]);
  const before = await frame();
  await page.keyboard.press("ArrowRight");
  await page.keyboard.press("Control+f");
  await page.locator(".pg-canvas").focus();
  expect(await levels(page)).toBe("image > crop > find");
  expect(await stepBack(page)).toBe("image > crop");
  expect(await stepBack(page)).toBe("image");
  assert.deepEqual(await frame(), before);

  await page.keyboard.press("Control+f");
  await takeTool(page, "図形", "四角形");
  expect(await levels(page)).toBe("place > find");
  expect(await stepBack(page)).toBe("place");
  expect(await stepBack(page)).toBe("image");
  // An open menu ends before anything else.
  await page.keyboard.press("Shift+F10");
  await expect(page.locator(".pg-context-menu")).toBeVisible();
  expect(await stepBack(page)).toBe("image");
  await expect(page.locator(".pg-context-menu")).toBeHidden();
  expect(await stepBack(page)).toBe("");
});
