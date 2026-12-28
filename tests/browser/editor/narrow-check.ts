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
import { panelToggle, resizeEditor, settled } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

const text = (value: string) => createTextBody([createParagraph([createTextRun(value)])]);

/** Three slides with one text box each. */
async function open(page: Page, width: number, height = 700): Promise<void> {
  await page.setViewportSize({ width, height });
  await page.goto(serverURL("playground"));
  const deck = createEmptyDeck();
  deck.slides = [1, 2, 3].map((n) =>
    createSlide(`s${n}`, [
      createTextBox(`title${n}`, createFrame(700000, 400000, 6000000, 800000), text("見出し")),
      createTextBox(`t${n}`, createFrame(700000, 5500000, 6000000, 800000), text(`${n}枚目`)),
    ]),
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

const element = (page: Page, id: string) => page.locator(`.pg-canvas .cx-element[data-element-id="${id}"]`);
const panel = (page: Page) => page.locator(".pg-inspector");

// A small editor has the right panel below the slide, which moves up so that the selection stays in view.
test("narrow-check: the panel from below leaves what is selected in view, at every height", async ({ page }) => {
  await open(page, 320);
  await page.evaluate(() => window.playground.canvas.select(["t1"]));
  await expect(page.locator(".pg-bubble")).toBeVisible();
  await panelToggle(page).click();
  const clear = async () => {
    const [text, over] = [(await element(page, "t1").boundingBox())!, (await panel(page).boundingBox())!];
    return over.y - (text.y + text.height);
  };
  await expect.poll(clear).toBeGreaterThan(0);
  await expect(page.locator(".pg-toolbar")).toBeHidden();
  await expect(page.locator(".pg-bubble")).toBeHidden();

  const edge = page.getByRole("separator", { name: "右のパネルの高さ" });
  const { x, y, width } = (await edge.boundingBox())!;
  const before = (await panel(page).boundingBox())!.height;
  await page.mouse.move(x + width / 2, y + 8);
  await page.mouse.down();
  await page.mouse.move(x + width / 2, y - 80, { steps: 4 });
  await page.mouse.up();
  await expect.poll(async () => (await panel(page).boundingBox())!.height).toBeGreaterThan(before + 60);
  await expect.poll(clear).toBeGreaterThan(0);
  await expect(edge).toHaveAttribute("aria-valuenow", String((await panel(page).boundingBox())!.height));

  await panelToggle(page).click();
  await expect(page.locator(".pg-toolbar")).toBeVisible();
  await expect(page.locator(".pg-bubble")).toBeVisible();
});

test("narrow-check: a press outside closes the panel and does what it does on the slide", async ({ page }) => {
  await open(page, 320);
  await page.evaluate(() => {
    const { canvas } = window.playground;
    canvas.view.setZoom("fit");
    canvas.select(["t1"]);
  });
  const selection = () => page.evaluate(() => window.playground.canvas.state.selection);
  await panelToggle(page).click();
  await settled(page);
  // A drag moves the element and leaves the panel open.
  const title = (await element(page, "title1").boundingBox())!;
  await page.mouse.move(title.x + 20, title.y + 5);
  await page.mouse.down();
  await page.mouse.move(title.x + 40, title.y + 15, { steps: 4 });
  await page.mouse.up();
  await expect(panel(page)).toBeVisible();
  assert.deepEqual(await selection(), ["title1"]);
  await page.evaluate(() => window.playground.canvas.select(["t1"]));
  const moved = (await element(page, "title1").boundingBox())!;
  await page.mouse.click(moved.x + 20, moved.y + 5);
  await expect(panel(page)).toBeHidden();
  assert.deepEqual(await selection(), ["title1"]);
});

test("narrow-check: Escape closes the panel first, and the text goes on being edited", async ({ page }) => {
  await open(page, 320);
  await page.evaluate(() => window.playground.canvas.startEditing("t1"));
  await panelToggle(page).click();
  await panel(page).getByRole("tab", { name: "ノート" }).focus();
  const mode = () => page.evaluate(() => window.playground.canvas.state.mode.kind);
  await page.keyboard.press("Escape");
  await expect(panel(page)).toBeHidden();
  assert.equal(await mode(), "text");
  await page.keyboard.type("X");
  await expect(element(page, "t1")).toContainText("X");
  await panelToggle(page).click();
  await expect(panel(page)).toBeVisible();
  await page.keyboard.press("Escape");
  await expect(panel(page)).toBeHidden();
  assert.equal(await mode(), "text");
});

test("narrow-check: the panels come back when the window gets wide", async ({ page }) => {
  await open(page, 1280, 800);
  const list = page.locator(".pg-slide-panel");
  await expect(list).toBeVisible();
  await resizeEditor(page, 500, 800);
  await expect(panel(page)).toBeHidden();
  await expect(list).toBeHidden();
  await resizeEditor(page, 1280, 800);
  await expect(panel(page)).toBeVisible();
  await expect(list).toBeVisible();
  await panelToggle(page).click();
  await resizeEditor(page, 500, 800);
  await resizeEditor(page, 1280, 800);
  await page.waitForTimeout(400);
  await expect(panel(page)).toBeHidden();
});

test("narrow-check: the controls without room in the header work from its menu", async ({ page }) => {
  await open(page, 320);
  const more = page.locator('.pg-header summary[aria-label="そのほか"]');
  const item = (name: string | RegExp) => page.locator(".pg-header-more").getByRole("button", { name });
  const text = () => page.evaluate(() => JSON.stringify(window.playground.canvas.editor.deck.slides[0]).includes("直した"));
  await more.click();
  await expect(item("元に戻す")).toBeDisabled();
  await expect(item(/^保存/)).toContainText("未保存");
  await page.keyboard.press("Escape");
  await page.evaluate(async () => {
    const { canvas, callTool } = window.playground;
    const edits = [{ type: "setPlainText", elementId: "t1", text: "直した" }];
    await callTool("edit_deck", { baseVersion: canvas.editor.version, title: "直す", edits });
  });
  await more.click();
  await item("元に戻す").click();
  await expect(item("元に戻す")).toBeHidden();
  assert.equal(await text(), false);
  // The keys of a menu lead to each item, and the search has the focus after it opens.
  await more.focus();
  await page.keyboard.press("Enter");
  await expect(item("検索と置換")).toBeVisible();
  await page.keyboard.press("End");
  await expect(item("PNG　このスライド")).toBeFocused();
  await item("検索と置換").focus();
  await page.keyboard.press("Enter");
  await expect(page.getByRole("textbox", { name: "検索する文字" })).toBeFocused();
  // How far an export is shows on the button of the menu.
  await more.evaluate((summary) => {
    const seen: string[] = [];
    Object.assign(window, { seen });
    new MutationObserver(() => seen.push(summary.textContent!)).observe(summary, { childList: true, subtree: true });
  });
  await more.click();
  await item("PNG　全スライド").click();
  await expect(page.locator(".pg-notice")).toContainText("書き出しました");
  const seen = await page.evaluate(() => (window as unknown as { seen: string[] }).seen);
  assert.deepEqual(seen.slice(-3), ["書き出し中 2 / 3", "書き出し中 3 / 3", ""]);
  // The choice for hidden slides stays in this menu too, and renames the exports in it.
  const hide = (hidden: true | null) =>
    page.evaluate((hidden) => {
      const { canvas } = window.playground;
      canvas.execute([{ type: "setSlideProps", slideId: canvas.editor.deck.slides[1]!.id, props: { hidden } }], "Hide");
    }, hidden);
  await hide(true);
  await more.click();
  await expect(item("PDF　非表示を除く2枚")).toBeVisible();
  await item("非表示のスライドも含める").click();
  await expect(item("PDF　全スライド")).toBeVisible();
  await expect(item("非表示のスライドも含める")).toBeFocused();
  await expect(item("非表示のスライドも含める")).toHaveAttribute("aria-pressed", "true");
  await hide(null);
  await more.click();
  // Wide enough, the header has every control again, and the menu closes for good.
  await more.click();
  await resizeEditor(page, 1280, 800);
  await expect(more).toBeHidden();
  await resizeEditor(page, 320, 700);
  await expect(more).toBeVisible();
  await expect(item("検索と置換")).toBeHidden();
  await resizeEditor(page, 1280, 800);
  await expect(page.locator('.pg-header [aria-label="検索と置換"]')).toBeVisible();
});

// A Mac takes Ctrl+H for itself, so that the button before the field is the way there.
test("narrow-check: the row to replace opens without its key", async ({ page }) => {
  await open(page, 320);
  await page.locator(".pg-canvas").focus();
  await page.keyboard.press("Control+f");
  await expect(page.getByRole("textbox", { name: "検索する文字" })).toBeFocused();
  await page.keyboard.press("Shift+Tab");
  await page.keyboard.press("Enter");
  await expect(page.getByRole("textbox", { name: "置き換える文字" })).toBeVisible();
});
