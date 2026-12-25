import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type ShapeElement,
} from "@ptica/extension-office/model";
import type { Page } from "playwright";
import { expect } from "playwright/test";
import { serverURL, test } from "../../playwright/fixtures.ts";

const LONG = "箱に入りきらない長い文章。".repeat(12);
const text = (value: string) =>
  createTextBody([createParagraph([createTextRun(value, { size: 1800 })])], { autofit: { kind: "none" }, wrap: true });
const marks = (page: Page) => page.locator(".pg-overflow-mark");
const count = (page: Page) => page.locator(".pg-footer .pg-overflow-count");
const shape = (page: Page, id: string) =>
  page.evaluate((id) => window.playground.canvas.editor.deck.slides[0]!.elements.find((element) => element.id === id) as ShapeElement, id);
const choose = (page: Page, name: string) => page.getByRole("menuitem", { name, exact: true }).click();
const choices = (page: Page) => page.locator(".pg-context-menu > button");

test.beforeEach(async ({ page }) => {
  await page.goto(serverURL("playground"));
  const deck = createEmptyDeck();
  deck.slides = [
    createSlide("s", [
      createTextBox("fits", createFrame(500000, 4500000, 3000000, 600000), text("短い")),
      createTextBox("long", createFrame(500000, 700000, 4000000, 600000), text(LONG)),
      createGroup("group", [createTextBox("inner", createFrame(6500000, 700000, 4000000, 600000), text(LONG))]),
    ]),
  ];
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  await expect(marks(page)).toHaveCount(2);
});

// A mark of one size stands on the lower edge of each text that overflows.
test("overflow-marks-check", async ({ page }) => {
  await expect(count(page)).toHaveText("はみ出し2");
  for (const zoom of [0.5, 1, 2]) {
    await page.evaluate((zoom) => window.playground.canvas.view.setZoom(zoom), zoom);
    const mark = (await marks(page).first().boundingBox())!;
    const frame = (await page.locator('.pg-canvas [data-element-id="long"]').first().boundingBox())!;
    expect([Math.round(mark.width), Math.round(mark.height)], `at ${zoom}`).toEqual([26, 22]);
    expect(mark.y + mark.height / 2).toBeCloseTo(frame.y + frame.height, 0);
    // The resize handle in the middle of the edge stays free.
    expect(mark.x + mark.width / 2).toBeCloseTo(frame.x + frame.width / 2 + 26, 0);
  }
  await page.getByRole("button", { name: "発表", exact: true }).click();
  await expect(page.locator(".pg-presentation")).toBeVisible();
  await expect(page.locator(".pg-presentation .pg-overflow-mark")).toHaveCount(0);
});

test("overflow-marks: the mark of a shape too narrow for it hangs below, and leaves the shape to the pointer", async ({ page }) => {
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), {
    ...createEmptyDeck(),
    slides: [createSlide("s", [createTextBox("small", createFrame(3000000, 2000000, 400000, 250000), text(LONG))])],
  });
  await expect(marks(page)).toHaveCount(1);
  const mark = (await marks(page).boundingBox())!;
  const frame = (await page.locator('.pg-canvas [data-element-id="small"]').first().boundingBox())!;
  expect(mark.x + mark.width / 2).toBeCloseTo(frame.x + frame.width / 2, 0);
  expect(mark.y - (frame.y + frame.height)).toBeCloseTo(9, 0);
  const [x, y] = [frame.x + frame.width / 2, frame.y + frame.height / 2];
  await page.mouse.move(x, y);
  await page.mouse.down();
  await page.mouse.move(x + 40, y, { steps: 4 });
  await page.mouse.up();
  await expect(choices(page)).toHaveCount(0);
  expect((await shape(page, "small")).frame.x).toBeGreaterThan(3000000);
});

test("overflow-marks: the menu sets how the text fits, as one step to undo", async ({ page }) => {
  const before = await shape(page, "long");
  await marks(page).first().click();
  await expect(choices(page)).toHaveText(["枠を文字に合わせる", "はみ出す文字を縮める", "このままにする"]);
  expect(await page.evaluate(() => window.playground.canvas.state.selection)).toEqual(["long"]);
  await choose(page, "枠を文字に合わせる");
  const grown = await shape(page, "long");
  expect(grown.text!.autofit).toEqual({ kind: "resizeShape" });
  expect(grown.frame.cy).toBeGreaterThan(before.frame.cy);
  await expect(marks(page)).toHaveCount(1);
  await page.keyboard.press("Control+z");
  expect(await shape(page, "long")).toEqual(before);
  await expect(marks(page)).toHaveCount(2);

  // A text in a group has the same choices.
  await marks(page).last().click();
  await choose(page, "はみ出す文字を縮める");
  await expect(marks(page)).toHaveCount(1);
  await expect(count(page)).toHaveText("はみ出し1");
});

test("overflow-marks: a text that is left as it is has no mark until it changes", async ({ page }) => {
  await marks(page).first().click();
  await choose(page, "このままにする");
  await expect(marks(page)).toHaveCount(1);
  await expect(count(page)).toHaveText("はみ出し2");
  await page.evaluate(() => window.playground.canvas.select(["long"]));
  await page.keyboard.press("ArrowRight");
  await page.waitForTimeout(500);
  await expect(marks(page)).toHaveCount(1);

  await page.keyboard.press("Enter");
  await page.keyboard.insertText("足した文");
  await expect(marks(page)).toHaveCount(2);
});

test("overflow-marks: the text that is typed has a mark, and a choice leaves the cursor in it", async ({ page }) => {
  await page.evaluate(() => window.playground.canvas.startEditing("fits"));
  await page.keyboard.insertText(LONG);
  await expect(marks(page)).toHaveCount(3);
  await expect(count(page)).toHaveText("はみ出し3");
  await expect(page.locator(".pg-issue", { hasText: "文字がはみ出しています" })).toBeVisible();
  await marks(page).last().click();
  await page.keyboard.press("Escape");
  await expect(choices(page)).toHaveCount(0);
  await page.keyboard.insertText("続き");
  await marks(page).last().click();
  await choose(page, "枠を文字に合わせる");
  await page.keyboard.insertText("と終わり");
  await expect(marks(page)).toHaveCount(2);
  const { text } = await shape(page, "fits");
  expect(text!.paragraphs[0]!.inlines.map((inline) => (inline.type === "text" ? inline.text : "")).join("")).toBe(
    `短い${LONG}続きと終わり`,
  );
});
