import assert from "node:assert/strict";
import { createEmptyDeck, createSlide } from "@ptica/extension-office/model";
import type { Page } from "playwright";
import { expect } from "playwright/test";
import { masterDeck } from "../../../packages/ooxml/examples/master-deck.ts";
import { designThumb, editMaster, settled, takeTool } from "../../playwright/editor-controls.ts";
import { add, fingers, middle, missed } from "../../playwright/fingers.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ hasTouch: true, isMobile: true, viewport: { width: 320, height: 700 } });

const HOLD_MS = 900;
const list = (page: Page) => page.locator(".pg-slide-panel");
const deckOrder = (page: Page) => page.evaluate(() => window.playground.canvas.editor.deck.slides.map(({ id }) => id));

test("list-touch-check", async ({ page }) => {
  // A long press on a slide opens its menu, and neither chooses nor drags anything.
  await page.goto(serverURL("playground"));
  const deck = createEmptyDeck();
  deck.slides = ["a", "b", "c"].map((id) => createSlide(id, []));
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  const touch = await fingers(page);
  await touch.tap(await middle(page, ".pg-slides-toggle"));
  await expect(list(page)).toBeVisible();
  const menu = page.getByRole("menu", { name: "スライドの操作" });
  const at = await middle(page, '.pg-thumb[data-slide-id="b"]');

  // A finger that moves scrolls the list.
  await touch.down(at);
  await touch.move(add(at, 0, 20));
  await page.waitForTimeout(HOLD_MS);
  await touch.up();
  await expect(menu).toBeHidden();

  await touch.down(at);
  await expect(menu).toBeVisible();
  await touch.move(add(at, 0, 60));
  await touch.up();
  await expect(menu).toBeVisible();
  assert.deepEqual(await deckOrder(page), ["a", "b", "c"]);
  assert.deepEqual(await missed(page), [], "the menu of a slide");
  await touch.tap(await middle(page, '.pg-context-menu [role="menuitem"]:has-text("並べ替え")'));
  await touch.tap(await middle(page, '.pg-context-menu [role="menuitem"]:has-text("先頭へ")'));
  assert.deepEqual(await deckOrder(page), ["b", "a", "c"]);
  await expect(menu).toBeHidden();
});

test("list-touch-check: the masters are edited with a finger in a window of 320 px", async ({ page }) => {
  await page.goto(serverURL("playground"));
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), masterDeck());
  const touch = await fingers(page);
  const at = async (place: string) => {
    await settled(page);
    assert.deepEqual(await missed(page), [], place);
  };
  await editMaster(page);
  await at("the panel of a master");
  await touch.tap(await middle(page, ".pg-panel-toggle"));
  await at("a master");
  await takeTool(page, "入力枠");
  await at("the placeholders");
  await page.keyboard.press("Escape");
  await touch.tap(await middle(page, ".pg-slides-toggle"));
  await expect(list(page)).toBeVisible();
  await at("the list of the masters");

  const row = designThumb(page, "タイトルと画像");
  await row.scrollIntoViewIfNeeded();
  const box = (await row.boundingBox())!;
  const point = { x: box.x + box.width / 2, y: box.y + box.height / 2 };
  await touch.down(point);
  const menu = page.getByRole("menu", { name: "レイアウトの操作" });
  await expect(menu).toBeVisible();
  await touch.up();
  await expect(menu).toBeVisible();
  await expect(row).toHaveAttribute("aria-current", "true");
  await at("the menu of a layout");
  const layouts = () => page.evaluate(() => window.playground.canvas.editor.deck.masterLayouts!.length);
  const before = await layouts();
  await touch.tap(await middle(page, '.pg-context-menu [role="menuitem"]:has-text("複製")'));
  assert.equal(await layouts(), before + 1);
});
