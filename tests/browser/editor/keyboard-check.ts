// What a person who has no pointer needs: every control shows that it has the focus, and what a pointer does on the slide
// has a way by keyboard.
import assert from "node:assert/strict";
import {
  createDeck,
  createFrame,
  createLine,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextRun,
} from "@ptica/extension-office/model";
import type { Page } from "playwright";
import { expect } from "playwright/test";
import { openColor, openSection, panelToggle, resizeEditor, settled } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

async function open(page: Page): Promise<void> {
  await page.goto(serverURL("playground"));
  const deck = createDeck();
  const text = (value: string, link?: { url: string }) =>
    createTextBody([createParagraph([createTextRun(value, { size: 4000, ...(link && { link }) })])]);
  const shape = (id: string, x: number, body = text(id)) =>
    createShape(id, "rect", createFrame(x, 2000000, 2400000, 1600000), { text: body });
  deck.slides = [
    createSlide("s", [
      shape("A", 500000),
      shape("B", 4500000),
      shape("C", 8500000, text("資料", { url: "https://example.com/" })),
      createLine("line", { x: 3500000, y: 5000000 }, { x: 8000000, y: 5000000 }),
    ]),
    createSlide("t", [shape("D", 500000)]),
  ];
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  await settled(page);
}

/** Goes through the page with Tab, and names each stop that does not show the focus or lies outside the window. */
async function unseenStops(page: Page, enough: number): Promise<string[]> {
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  const unseen: string[] = [];
  let stops = 0;
  for (; stops < 150; stops++) {
    await page.keyboard.press("Tab");
    const problem = await page.evaluate(() => {
      const stop = document.activeElement as HTMLElement;
      if (stop === document.body) return "end";
      const ring = (node: Element | null, up: number): boolean => {
        if (!node || !up) return false;
        const { outlineStyle, outlineWidth, boxShadow } = getComputedStyle(node);
        return (outlineStyle !== "none" && Number.parseFloat(outlineWidth) > 0) || boxShadow !== "none" || ring(node.parentElement, up - 1);
      };
      const box = stop.getBoundingClientRect();
      const inside = box.width > 0 && box.height > 0 && box.bottom > 0 && box.right > 0 && box.top < innerHeight && box.left < innerWidth;
      return ring(stop, 3) && inside ? "" : `${stop.className} ${stop.getAttribute("aria-label") ?? stop.textContent}`;
    });
    if (problem === "end") break;
    if (problem) unseen.push(problem);
  }
  assert.ok(stops >= enough, `Only ${stops} stops`);
  return unseen;
}

test("keyboard-check", async ({ page }) => {
  // Every control of the editor shows the focus, with a shape selected, in a narrow window, and among the masters.
  await open(page);
  await page.evaluate(() => window.playground.canvas.select(["A"]));
  assert.deepEqual(await unseenStops(page, 40), []);
  // The panels close and open a moment after the width changed.
  await resizeEditor(page, 320, 700);
  await expect(panelToggle(page)).toHaveAttribute("aria-expanded", "false");
  assert.deepEqual(await unseenStops(page, 10), []);
  await resizeEditor(page, 1280, 720);
  await expect(panelToggle(page)).toHaveAttribute("aria-expanded", "true");
  await page.evaluate(() => window.playground.canvas.openDesign(window.playground.canvas.editor.deck.masterLayouts![1]!.id));
  await settled(page);
  assert.deepEqual(await unseenStops(page, 40), []);
});

/** Chooses an item of the menu of the selection with the keys alone, by the words on the way to it. */
async function chooseByKey(page: Page, ...names: string[]): Promise<void> {
  await page.keyboard.press("Shift+F10");
  for (const [i, name] of names.entries()) {
    const words = () => page.evaluate(() => document.activeElement!.firstChild!.textContent);
    for (let step = 0; (await words()) !== name; step++) {
      assert.ok(step < 40, `No item ${name}`);
      await page.keyboard.press("ArrowDown");
    }
    await page.keyboard.press(i < names.length - 1 ? "ArrowRight" : "Enter");
  }
  await settled(page);
}

test("keyboard-check: some of the things are selected together, joined by a line and grouped", async ({ page }) => {
  await open(page);
  const elements = () => page.evaluate(() => window.playground.canvas.editor.deck.slides[0]!.elements);
  await page.locator(".pg-canvas").focus();
  await page.keyboard.press("Tab");
  await chooseByKey(page, "ほかのものも選ぶ", "図形、資料");
  assert.deepEqual(await page.evaluate(() => window.playground.canvas.state.selection), ["A", "C"]);
  await chooseByKey(page, "線でつなぐ", "直線");
  const connected = (await elements()).at(-1) as unknown as { connections: Record<"start" | "end", { elementId: string }> };
  assert.deepEqual([connected.connections.start.elementId, connected.connections.end.elementId], ["A", "C"]);
  // The focus is on the slide again, where the next key goes.
  await expect(page.locator(".pg-canvas")).toBeFocused();

  await page.evaluate(() => window.playground.canvas.select(["line"]));
  await chooseByKey(page, "端をつなぐ", "終点をつなぐ", "図形、B");
  const line = (await elements()).find(({ id }) => id === "line") as unknown as { connections: object };
  assert.deepEqual(line.connections, { end: { elementId: "B", side: "left" } });
});

test("keyboard-check: the replacement opens from the search window without its key, which a Mac takes", async ({ page }) => {
  await open(page);
  await page.locator(".pg-canvas").focus();
  await page.keyboard.press("Control+f");
  await page.keyboard.press("Shift+Tab");
  await expect(page.getByRole("button", { name: "置換を開く" })).toBeFocused();
  await page.keyboard.press("Enter");
  await expect(page.getByRole("textbox", { name: "置き換える文字" })).toBeVisible();
});

test("keyboard-check: a link of a presented slide shows the focus and opens", async ({ page }) => {
  await open(page);
  await page.evaluate(() => {
    window.open = (url) => {
      document.body.dataset.opened = String(url);
      return null;
    };
  });
  await page.locator(".pg-canvas").focus();
  await page.keyboard.press("Shift+F5");
  const link = page.locator(".pg-presentation").getByRole("link", { name: "資料" });
  await page.keyboard.press("Tab");
  await expect(link).toBeFocused();
  assert.notEqual(await link.evaluate((node) => getComputedStyle(node).outlineStyle), "none");
  await page.keyboard.press("Enter");
  await expect(page.locator("body")).toHaveAttribute("data-opened", "https://example.com/");
});

test("keyboard-check: an enlarged slide of a comparison moves with the keys", async ({ page }) => {
  await open(page);
  await page.evaluate(async () => {
    const { canvas, callTool } = window.playground;
    await callTool("edit_deck", {
      baseVersion: canvas.editor.version,
      title: "直す",
      edits: [{ type: "setPlainText", elementId: "A", text: "直した" }],
    });
  });
  await page.locator(".pg-notice").getByRole("button", { name: "確認する" }).click();
  await page.locator(".pg-compare-open").first().click();
  const view = page.locator(".pg-compare-viewport");
  await view.focus();
  for (let i = 0; i < 4; i++) await page.keyboard.press("+");
  const place = () => view.evaluate((node) => [node.scrollLeft, node.scrollTop]);
  const [left, top] = await place();
  await page.keyboard.press("Shift+ArrowRight");
  await page.keyboard.press("Shift+ArrowDown");
  const [right, below] = await place();
  assert.ok(right! > left! && below! > top!, `${[left, top]} to ${[right, below]}`);
});

test("keyboard-check: undo works beside the controls of the panel that take no text", async ({ page }) => {
  await open(page);
  await page.evaluate(() => window.playground.canvas.select(["A"]));
  await openSection(page, "arrange");
  const flip = page.locator(".pg-inspector").getByRole("button", { name: "左右に反転", exact: true });
  const flipped = () => page.evaluate(() => window.playground.canvas.editor.deck.slides[0]!.elements[0]!.frame.flipH);
  await flip.focus();
  await page.keyboard.press("Space");
  await expect.poll(flipped).toBe(true);
  await expect(flip).toBeFocused();
  await page.keyboard.press("Control+z");
  await expect.poll(flipped).toBe(false);
  await expect(flip).toBeFocused();
  await expect(flip).toHaveAttribute("aria-pressed", "false");

  const color = await openColor(page, "塗りの色");
  const bar = color.getByRole("slider", { name: "不透明度", exact: true });
  await bar.focus();
  const before = await bar.inputValue();
  await page.keyboard.press("ArrowLeft");
  await expect(bar).not.toHaveValue(before);
  await page.keyboard.press("Control+z");
  await expect(bar).toHaveValue(before);
  await expect(bar).toBeFocused();
});
