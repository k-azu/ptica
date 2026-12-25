import assert from "node:assert/strict";
import { createEmptyDeck, createFrame, createShape, createSlide } from "@ptica/extension-office/model";
import type { Page } from "playwright";
import { expect } from "playwright/test";
import { insertWithTool, takeTool } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

const shape = (id: string, x: number, y: number) => createShape(id, "rect", createFrame(x, y, 2400000, 1200000));

async function open(page: Page, ...elements: ReturnType<typeof shape>[]): Promise<void> {
  await page.goto(serverURL("playground"));
  const deck = createEmptyDeck();
  deck.slides = [createSlide("s", elements)];
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
}
const elements = (page: Page) => page.evaluate(() => window.playground.canvas.editor.deck.slides[0]!.elements);
/** The client coordinates of a point of the slide, given in EMU. */
const at = (page: Page, x: number, y: number) =>
  page.evaluate(
    ([x, y]) => {
      const box = document.querySelector(".pg-canvas .cx-slide")!.getBoundingClientRect();
      const { cx, cy } = window.playground.canvas.editor.deck.slideSize;
      return [box.x + (x! / cx) * box.width, box.y + (y! / cy) * box.height] as const;
    },
    [x, y],
  );
const near = (actual: number, expected: number, message: string) =>
  assert.ok(Math.abs(actual - expected) < 60000, `${message}: ${actual} is not near ${expected}`);

// A drag gives the new shape its place and its size.
test("placing-check", async ({ page }) => {
  await open(page);
  await takeTool(page, "図形", "四角形");
  const tool = page.locator('.pg-toolbar > [aria-label="図形を挿入"]');
  await expect(tool).toHaveAttribute("aria-pressed", "true");
  await page.mouse.move(...(await at(page, 1000000, 1000000)));
  assert.equal(await page.locator(".pg-stage").evaluate((node) => getComputedStyle(node).cursor), "crosshair");
  await page.mouse.down();
  await page.mouse.move(...(await at(page, 4000000, 2500000)), { steps: 4 });
  await page.mouse.up();
  const [placed] = await elements(page);
  const { x, y, cx, cy } = (placed as { frame: { x: number; y: number; cx: number; cy: number } }).frame;
  near(x, 1000000, "x");
  near(y, 1000000, "y");
  near(cx, 3000000, "cx");
  near(cy, 1500000, "cy");
  await expect(tool).not.toHaveAttribute("aria-pressed");
});

test("placing-check: what is inserted in a row does not cover what is there", async ({ page }) => {
  await open(page);
  for (const name of ["四角形", "楕円", "四角形"]) {
    await insertWithTool(page, "図形", name);
    await page.evaluate(() => window.playground.canvas.select([]));
  }
  const frames = (await elements(page)).map((element) => (element as { frame: { x: number; y: number; cx: number; cy: number } }).frame);
  assert.equal(frames.length, 3);
  for (const [i, a] of frames.entries())
    for (const b of frames.slice(i + 1))
      assert.ok(a.x + a.cx <= b.x || b.x + b.cx <= a.x || a.y + a.cy <= b.y || b.y + b.cy <= a.y, "two of them overlap");
});

test("placing-check: a point on the edge of a shape draws a line that both shapes hold", async ({ page }) => {
  await open(page, shape("from", 1500000, 1500000), shape("to", 7500000, 4000000));
  await page.mouse.move(...(await at(page, 2700000, 2100000)));
  const start = page.locator('.pg-connection-start[data-side="right"]');
  await expect(start).toBeVisible();
  const box = (await start.boundingBox())!;
  await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2);
  await page.mouse.down();
  await page.mouse.move(...(await at(page, 8700000, 4600000)), { steps: 5 });
  await page.mouse.up();
  const { connections } = (await elements(page))[2] as unknown as { connections: Record<"start" | "end", { elementId: string }> };
  assert.deepEqual([connections.start.elementId, connections.end.elementId], ["from", "to"]);
});

test("placing-check: a narrow editor shows the guidance clear of the toolbar", async ({ page }) => {
  await page.setViewportSize({ width: 320, height: 640 });
  await open(page);
  const panel = page.locator(".pg-inspector");
  if (await panel.isVisible()) await page.locator(".pg-panel-toggle").click();
  await takeTool(page, "図形", "四角形");
  const status = page.locator(".pg-status");
  await expect(status).toContainText("Esc でやめる");
  const [text, bar] = [(await status.boundingBox())!, (await page.locator(".pg-toolbar").boundingBox())!];
  assert.ok(text.y + text.height <= bar.y, "the toolbar covers the guidance");
  assert.ok(text.x >= 0 && text.x + text.width <= 320, "the guidance leaves the window");
});
