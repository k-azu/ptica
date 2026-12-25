import assert from "node:assert/strict";
import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
} from "@ptica/extension-office/model";
import type { Page } from "playwright";
import { expect } from "playwright/test";
import { resizeEditor } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

const text = (value: string) => createTextBody([createParagraph([createTextRun(value)])], { autofit: { kind: "none" } });
const LONG = "箱に入りきらない長い文章。".repeat(12);

const state = (page: Page) => page.evaluate(() => window.playground.canvas.state);
const box = async (page: Page, selector: string) => (await page.locator(selector).first().boundingBox())!;
const zoomTo = (page: Page, name: string) => page.locator('.pg-footer select[aria-label="表示倍率"]').selectOption({ label: name });
const scrolled = (page: Page) => page.locator(".pg-stage").evaluate((node) => ({ left: node.scrollLeft, top: node.scrollTop }));

test("footer-check", async ({ page }) => {
  await page.goto(serverURL("playground"));
  const deck = createEmptyDeck();
  const table = createTable("table", createFrame(6000000, 1000000, 3000000, 800000), 2, 2);
  deck.slides = [
    createSlide("s", [
      createTextBox("fits", createFrame(500000, 500000, 3000000, 600000), text("短い")),
      createTextBox("long", createFrame(500000, 1500000, 2000000, 400000), text(LONG)),
      createGroup("group", [createTextBox("inner", createFrame(500000, 6000000, 2000000, 400000), text(LONG))]),
      table,
    ]),
    createSlide("empty"),
  ];
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  const count = page.locator(".pg-footer .pg-overflow-count");
  await expect(count).toHaveText("はみ出し2");
  await expect(count).toHaveAccessibleName("はみ出し 2");
  await count.click();
  assert.deepEqual((await state(page)).selection, ["long"]);
  await zoomTo(page, "200%");
  await count.click();
  assert.deepEqual((await state(page)).selection, ["group"], "a text in a group selects the group");
  const element = await box(page, '.pg-canvas [data-element-id="group"]');
  const dock = await box(page, ".pg-dock");
  assert.ok(element.y + element.height <= dock.y, "the selected text is scrolled out from under the toolbar");
  await count.click();
  assert.deepEqual((await state(page)).selection, ["long"], "the first follows the last");
  // The count waits for the slide to stay the same. The text being typed counts too.
  await page.evaluate(() => window.playground.canvas.startEditing("fits"));
  await page.keyboard.insertText(LONG);
  await expect(page.locator('.pg-canvas [contenteditable="true"]')).toContainText("長い文章");
  await expect(count).toHaveText("はみ出し3");
  await page.evaluate(() => window.playground.canvas.selectSlide(1));
  await expect(count).toBeHidden();
});

test("footer-check: fits the slide above the toolbar, to the width and to what is selected", async ({ page }) => {
  await page.goto(serverURL("playground"));
  const deck = createEmptyDeck();
  deck.slides = [createSlide("s", [createShape("shape", "rect", createFrame(7000000, 5000000, 900000, 600000))])];
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  const option = page.locator('.pg-footer option[value="selection"]');
  const choice = page.locator('.pg-footer select[aria-label="表示倍率"]');
  await choice.focus();
  await expect(option).toBeDisabled();
  for (const [width, height] of [
    [1280, 800],
    [700, 900],
    [1280, 480],
  ] as const) {
    await resizeEditor(page, width, height);
    await zoomTo(page, "画面に合わせる");
    await expect
      .poll(
        async () => {
          const slide = await box(page, ".pg-canvas"),
            dock = await box(page, ".pg-dock"),
            stage = await box(page, ".pg-stage");
          return (
            slide.y >= stage.y && slide.y + slide.height <= dock.y && slide.x >= stage.x && slide.x + slide.width <= stage.x + stage.width
          );
        },
        { message: `the whole slide shows beside the toolbar at ${width}x${height}` },
      )
      .toBe(true);
  }
  await zoomTo(page, "幅に合わせる");
  const stage = await page.locator(".pg-stage").evaluate((node) => ({ width: node.clientWidth, height: node.clientHeight }));
  const slide = await box(page, ".pg-canvas");
  assert.ok(Math.abs(slide.width - (stage.width - 48)) < 1, `the slide takes the width: ${slide.width} of ${stage.width}`);
  assert.ok(slide.height > stage.height, "and is taller than the view");
  await resizeEditor(page, 1000, 480);
  await expect.poll(async () => (await box(page, ".pg-canvas")).width).toBeLessThan(slide.width);
  assert.equal((await state(page)).view.fit, "fit-width");

  await resizeEditor(page, 1280, 800);
  await page.evaluate(() => window.playground.canvas.select(["shape"]));
  await page.locator(".pg-canvas").focus();
  await choice.focus();
  await expect(option).toBeEnabled();
  await zoomTo(page, "選んだものに合わせる");
  assert.equal((await state(page)).view.fit, null);
  assert.ok((await state(page)).view.zoom > 1.5);
  const shape = await box(page, '.pg-canvas [data-element-id="shape"]'),
    dock = await box(page, ".pg-dock"),
    area = await box(page, ".pg-stage");
  assert.ok(shape.y >= area.y && shape.y + shape.height <= dock.y, "the selection shows above the toolbar");
  const middle = await page.locator(".pg-stage").evaluate((node) => node.getBoundingClientRect().left + node.clientWidth / 2);
  assert.ok(Math.abs(shape.x + shape.width / 2 - middle) < 2, "and in the middle");
  await zoomTo(page, "選んだものに合わせる");
  assert.ok(await choice.inputValue(), "the zoom shows again after the choice");
});

test("footer-check: Space or the middle button moves the view, and Space still types and presses", async ({ page }) => {
  await page.goto(serverURL("playground"));
  const deck = createEmptyDeck();
  deck.slides = [
    createSlide("s", [
      createShape("shape", "rect", createFrame(2000000, 2000000, 6000000, 3000000)),
      createTextBox("text", createFrame(500000, 200000, 4000000, 800000), text("文字")),
    ]),
  ];
  await page.evaluate((deck) => {
    window.playground.replaceDocument(deck, {});
    window.playground.canvas.view.setZoom(2);
    document.addEventListener("paste", () => document.body.toggleAttribute("data-pasted", true), true);
  }, deck);
  const stage = page.locator(".pg-stage");
  await stage.evaluate((node) => node.scrollTo(200, 200));
  await page.locator(".pg-canvas").focus();
  const area = await box(page, ".pg-stage");
  const at = { x: area.x + area.width / 2, y: area.y + 200 };
  const drag = async (button: "left" | "middle") => {
    await page.mouse.move(at.x, at.y);
    await page.mouse.down({ button });
    await expect(stage).toHaveAttribute("data-pan", "moving");
    assert.equal(
      await page.evaluate(({ x, y }) => getComputedStyle(document.elementFromPoint(x, y)!).cursor, at),
      "grabbing",
      "the cursor holds the slide",
    );
    await page.mouse.move(at.x - 60, at.y - 40, { steps: 3 });
    await page.mouse.up({ button });
  };
  const deckBefore = await page.evaluate(() => window.playground.canvas.editor.deck);
  await drag("middle");
  assert.deepEqual(await scrolled(page), { left: 260, top: 240 });
  // The paste of a middle press comes after the events of its release.
  await page.waitForTimeout(200);
  await expect(page.locator("body"), "the release pasted nothing").not.toHaveAttribute("data-pasted");
  await page.keyboard.down("Space");
  await expect(stage).toHaveAttribute("data-pan", "ready");
  await drag("left");
  await page.keyboard.up("Space");
  await expect(stage).not.toHaveAttribute("data-pan");
  assert.deepEqual(await scrolled(page), { left: 320, top: 280 });
  assert.deepEqual((await state(page)).selection, [], "the shape under the pointer was not pressed");
  assert.deepEqual(await page.evaluate(() => window.playground.canvas.editor.deck), deckBefore);

  await page.evaluate(() => window.playground.canvas.startEditing("text"));
  await page.keyboard.press("End");
  await page.keyboard.press("Space");
  await page.keyboard.type("a");
  await expect(page.locator('.pg-canvas [contenteditable="true"]')).toHaveText("文字 a");
  await page.keyboard.press("Escape");
  await page.getByRole("button", { name: "拡大", exact: true }).focus();
  const { zoom } = (await state(page)).view;
  await page.keyboard.press("Space");
  assert.ok((await state(page)).view.zoom > zoom, "Space presses the focused button");
});

test("footer-check: opens the key list over the text being edited, and goes back to the text", async ({ page }) => {
  await page.goto(serverURL("playground"));
  const deck = createEmptyDeck();
  deck.slides = [createSlide("s", [createTextBox("text", createFrame(500000, 500000, 3000000, 600000), text("AB"))])];
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  await page.evaluate(() => {
    window.playground.canvas.startEditing("text");
    window.playground.canvas.text.setSelection(1, 1);
  });
  const list = page.getByRole("dialog", { name: "キーの一覧", exact: true });
  await page.keyboard.press("ControlOrMeta+/");
  await expect(list).toBeVisible();
  for (const [width, height] of [
    [1280, 800],
    [320, 480],
  ] as const) {
    await resizeEditor(page, width, height);
    const size = await box(page, ".pg-key-list");
    assert.ok(size.x >= 0 && size.x + size.width <= width && size.y >= 0 && size.y + size.height <= height, `the list fits ${width}px`);
    const wide = await page.locator(".pg-key-groups").evaluate((node) => node.scrollWidth - node.clientWidth);
    assert.equal(wide, 0, `the list needs no scroll to the side at ${width}px`);
  }
  // The list has the keyboard, and the ring that says so is not cut by the frame of the list.
  const ring = await page.locator(".pg-key-groups").evaluate((node) => {
    const { outlineStyle, outlineWidth, outlineOffset } = getComputedStyle(node);
    return {
      focused: node === document.activeElement,
      outlineStyle,
      over: Number.parseFloat(outlineWidth) + Number.parseFloat(outlineOffset),
    };
  });
  assert.deepEqual(ring, { focused: true, outlineStyle: "solid", over: 0 });
  // The arrow keys scroll the list, and nothing behind it changes.
  await page.keyboard.press("End");
  await expect.poll(() => page.locator(".pg-key-groups").evaluate((node) => node.scrollTop)).toBeGreaterThan(0);
  await page.keyboard.press("Delete");
  await page.keyboard.press("Escape");
  await expect(list).toBeHidden();
  await page.keyboard.insertText("x");
  await expect(page.locator('.pg-canvas [contenteditable="true"]')).toHaveText("AxB");
  await page.getByRole("button", { name: "キーの一覧", exact: true }).click();
  await expect(list).toBeVisible();
  await page.keyboard.press("ControlOrMeta+/");
  await expect(list).toBeHidden();
});
