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
import { insertWithTool } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

const show = (page: Page) => page.locator(".pg-presentation");
const place = (page: Page) => page.locator(".pg-presentation-place");
const fills = (page: Page) => page.evaluate(() => document.fullscreenElement?.classList.contains("pg-presentation") ?? false);
const slideId = (page: Page) => page.evaluate(() => window.playground.canvas.state.slideId);
const NOTES = Array.from({ length: 60 }, (_, line) => `Line ${line}`).join("\n");

test.beforeEach(async ({ page }) => {
  await page.goto(serverURL("playground"));
  const deck = createEmptyDeck();
  deck.slides = ["one", "two", "three"].map((id) => ({
    ...createSlide(id, [
      createTextBox(`${id}-text`, createFrame(500000, 700000, 4000000, 600000), createTextBody([createParagraph([createTextRun(id)])])),
    ]),
    notes: NOTES,
  }));
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  await page.locator(".pg-canvas").focus();
});

// It fills the screen from the slide shown, goes on with presses and keys, and leads back to the last slide.
test("present-check", async ({ page }) => {
  await insertWithTool(page, "グラフ", "棒");
  await page.getByRole("button", { name: "発表", exact: true }).click();
  await expect.poll(() => fills(page)).toBe(true);
  await expect(page.locator(".pg-notice")).toHaveCount(0);
  // A chart takes no input, so a press on it goes on too.
  await page.locator('.pg-presentation [data-custom-interactive="false"]').first().click();
  await expect(place(page)).toHaveText("2 / 3");
  // The browser presses the button that has the focus.
  await page.keyboard.press("Tab");
  await expect(page.getByRole("button", { name: "前へ", exact: true })).toBeFocused();
  await page.keyboard.press("Space");
  await expect(place(page)).toHaveText("1 / 3");
  await page.keyboard.press("ArrowRight");
  await page.keyboard.press("ArrowRight");
  await page.keyboard.press("ArrowRight");
  await expect(page.locator(".pg-presentation-end")).toBeVisible();
  await page.keyboard.press("ArrowRight");
  await expect(show(page)).toHaveCount(0);
  await expect.poll(() => page.evaluate(() => document.fullscreenElement)).toBeNull();
  expect(await slideId(page)).toBe("three");
});

test("present-check: hides the bar after a press of its button, and not while the keyboard is on it", async ({ page }) => {
  await page.getByRole("button", { name: "発表", exact: true }).click();
  const bar = page.locator(".pg-presentation-controls");
  await page.getByRole("button", { name: "次へ", exact: true }).click();
  await expect(place(page)).toHaveText("2 / 3");
  // The keys stay with the presentation, so Space goes on and does not press a button.
  await page.getByRole("button", { name: "前へ", exact: true }).click();
  await page.keyboard.press("Space");
  await expect(place(page)).toHaveText("2 / 3");
  await expect(bar).toHaveCSS("opacity", "0", { timeout: 6000 });
  // A press where the bar was goes on.
  const box = (await bar.boundingBox())!;
  await page.evaluate(
    ([x, y]) => document.elementFromPoint(x!, y!)!.dispatchEvent(new MouseEvent("click", { bubbles: true })),
    [box.x + box.width / 2, box.y + box.height / 2],
  );
  await expect(place(page)).toHaveText("3 / 3");
  await page.mouse.move(200, 200);
  await expect(bar).toHaveCSS("opacity", "1");
  await page.keyboard.press("Tab");
  await page.waitForTimeout(3500);
  await expect(bar).toHaveCSS("opacity", "1");
});

test("present-check: shows its keys over the slides", async ({ page }) => {
  await page.keyboard.press("F5");
  await expect.poll(() => fills(page)).toBe(true);
  await page.keyboard.press("Control+/");
  const list = page.locator(".pg-presentation .pg-key-list");
  await expect(list.getByRole("heading", { level: 3 })).toHaveText(["発表"]);
  await list.getByRole("button", { name: "閉じる", exact: true }).click();
  await expect(list).toHaveCount(0);
  await expect(place(page)).toHaveText("1 / 3");
});

test("present-check: keeps the window of the audience in step, and scrolls the notes with the keys", async ({ page }) => {
  await page.keyboard.press("Alt+F5");
  const notes = page.locator(".pg-presenter-notes");
  const top = () => notes.evaluate((node) => node.scrollTop);
  await page.keyboard.press("Control+ArrowDown");
  await expect.poll(top).toBeGreaterThan(100);
  await notes.evaluate((node) => node.scrollTo(0, 0));
  await notes.focus();
  await page.keyboard.press("ArrowDown");
  await expect.poll(top).toBeGreaterThan(0);
  const opening = page.waitForEvent("popup");
  await page.getByRole("button", { name: "聞く人の画面を開く", exact: true }).click();
  const audience = await opening;
  const slide = audience.locator(".cx-slide");
  await expect(slide).toHaveAttribute("data-slide-id", "one");
  // The audience's window takes presses and keys as well.
  await slide.click();
  await expect(slide).toHaveAttribute("data-slide-id", "two");
  await expect(place(page)).toHaveText("2 / 3");
  await page.getByRole("button", { name: "画面を黒く", exact: true }).click();
  await expect(slide).toHaveCount(0);
  await expect(page.locator(".pg-presentation-shade")).toHaveText("黒くしています");
  await audience.keyboard.press("b");
  await expect(page.locator(".pg-presentation-shade")).toBeHidden();
  await audience.keyboard.press("End");
  await audience.keyboard.press("ArrowRight");
  await expect(audience.locator("body")).toHaveText("発表の終わりです");
  // The window closes as the key goes down, so it takes no key up.
  await Promise.all([audience.waitForEvent("close"), audience.keyboard.down("ArrowRight")]);
  await expect(show(page)).toHaveCount(0);
});
