// The popover of a link with the focus, the selection and the places that only a browser has.
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type ShapeElement,
} from "@ptica/extension-office/model";
import type { Page } from "playwright";
import { expect } from "playwright/test";
import { settled } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

const text = (value: string) => createTextBody([createParagraph([createTextRun(value, { size: 2400 })])]);
const popover = (page: Page) => page.getByRole("dialog", { name: "リンク" });
const field = (page: Page) => popover(page).getByLabel("行き先");
const bubble = (page: Page, name: string) => page.locator(".pg-bubble").getByRole("button", { name, exact: true });
const runs = (page: Page) =>
  page.evaluate(() => {
    const [box] = window.playground.canvas.editor.deck.slides[0]!.elements as ShapeElement[];
    return box!.text!.paragraphs[0]!.inlines.map((inline) => [inline.type === "text" ? inline.text : "", inline.style.link]);
  });
const edit = async (page: Page, from: number, to: number) => {
  await page.evaluate(
    ([from, to]) => {
      window.playground.canvas.startEditing("text");
      window.playground.canvas.text.setSelection(from!, to!);
    },
    [from, to],
  );
  await expect(page.locator('.pg-canvas [contenteditable="true"]')).toBeFocused();
};
const highlighted = (page: Page) => page.evaluate(() => [...(CSS.highlights.get("pg-link-words") ?? [])].map(String));

test.beforeEach(async ({ page }) => {
  await page.goto(serverURL("playground"));
  const deck = createEmptyDeck();
  deck.slides = [
    createSlide("one", [createTextBox("text", createFrame(1500000, 1200000, 6000000, 900000), text("詳しくは料金の案内を見る"))]),
    createSlide("two", [createTextBox("two-title", createFrame(1500000, 1200000, 6000000, 900000), text("重点施策"), { role: "title" })]),
  ];
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
});

// Ctrl+K opens it below the words, which stay marked, and the person types on after it.
test("link-popover-check", async ({ page }) => {
  await edit(page, 4, 9);
  await page.keyboard.press("Control+k");
  await expect(field(page)).toBeFocused();
  expect(await highlighted(page)).toEqual(["料金の案内"]);
  const words = await page.evaluate(() => {
    const { left, bottom } = window.playground.canvas.text.drawnRange(4, 9)!.getBoundingClientRect();
    return { left, bottom };
  });
  const box = (await popover(page).boundingBox())!;
  expect(box.x).toBeCloseTo(words.left, -1);
  expect(box.y).toBeGreaterThanOrEqual(words.bottom);
  expect(box.y).toBeLessThan(words.bottom + 10);
  expect(box.width).toBe(300);

  await page.keyboard.type("javascript:alert(1)");
  await page.keyboard.press("Enter");
  await expect(popover(page).getByRole("alert")).toHaveText("付けられるのは、http、https、mailto のリンクだけです");
  await expect(field(page)).toBeFocused();
  await field(page).fill("example.com/price");
  await page.keyboard.press("Enter");
  await expect(popover(page)).toHaveCount(0);
  expect(await highlighted(page)).toEqual([]);
  expect((await runs(page))[1]).toEqual(["料金の案内", { url: "https://example.com/price" }]);
  await page.keyboard.press("ArrowRight");
  await page.keyboard.press("End");
  await page.keyboard.type("。");
  expect((await runs(page)).at(-1)).toEqual(["を見る。", undefined]);
});

test("link-popover: the keyboard chooses a slide, and a press on the slide closes the popover", async ({ page }) => {
  await edit(page, 4, 9);
  await page.keyboard.press("Control+k");
  await page.keyboard.press("Tab");
  await page.keyboard.press("ArrowDown");
  await page.keyboard.press("ArrowDown");
  await page.keyboard.press("Enter");
  await expect(popover(page)).toHaveCount(0);
  expect((await runs(page))[1]).toEqual(["料金の案内", { slideId: "two" }]);
  await page.keyboard.press("Control+k");
  await expect(popover(page).getByRole("option", { selected: true })).toHaveText("2　重点施策");
  await page.mouse.click(
    ...(await page.evaluate((): [number, number] => {
      const { left, top } = window.playground.canvas.text.drawnRange(1, 2)!.getBoundingClientRect();
      return [left + 2, top + 5];
    })),
  );
  await expect(popover(page)).toHaveCount(0);
  expect(await page.evaluate(() => window.playground.canvas.state.mode.kind)).toBe("text");
});

test("link-popover: the bubble and the panel open the same popover, one at a time", async ({ page }) => {
  await edit(page, 4, 9);
  await bubble(page, "リンク").click();
  await expect(field(page)).toBeFocused();
  await page.keyboard.press("Escape");
  await expect(page.locator('.pg-canvas [contenteditable="true"]')).toBeFocused();
  await page.locator(".pg-properties summary", { hasText: "文字の詳細" }).click();
  await page.locator('.pg-properties [data-field-key="link"]').click();
  await expect(popover(page)).toHaveCount(1);
  await field(page).fill("example.com");
  await popover(page).getByRole("button", { name: "決定" }).click();
  expect((await runs(page))[1]).toEqual(["料金の案内", { url: "https://example.com" }]);
  await settled(page);
  await bubble(page, "リンク").click();
  await popover(page).getByRole("button", { name: "リンクを外す" }).click();
  expect(await runs(page)).toEqual([["詳しくは料金の案内を見る", undefined]]);
});
