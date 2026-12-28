import assert from "node:assert/strict";
import { mkdirSync, writeFileSync } from "node:fs";
import { createEmptyDeck, createFrame, createShape, createSlide, type Fill, type ShapeElement } from "@ptica/extension-office/model";
import type { renderSlidePng } from "@ptica/renderer/adapter";
import { build } from "esbuild";
import { PNG } from "pngjs";
import { exportPptx, importPptx } from "../../fixtures/office-sdk.ts";
import { openColor, settled } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1500, height: 1000 } });
test("gradient-tile-check", async ({ page }) => {
  await page.goto(serverURL("playground"));
  await page.waitForFunction(() => !!window.playground);
  const bundle = await build({
    stdin: {
      contents:
        'import { renderSlidePng } from "@ptica/renderer/adapter"; import { officeRenderOptions } from "./tests/fixtures/office-render-options.ts"; window.gradientPng = (deck, id, options) => renderSlidePng(deck, id, officeRenderOptions(options));',
      resolveDir: process.cwd(),
    },
    bundle: true,
    write: false,
    format: "iife",
    platform: "browser",
  });
  await page.addScriptTag({ content: bundle.outputFiles[0]!.text });
  const deck = createEmptyDeck();
  deck.slideSize = { cx: 200 * 9525, cy: 100 * 9525 };
  const fill: Extract<Fill, { kind: "gradient" }> = {
    kind: "gradient",
    angle: 0,
    scaled: true,
    tileRect: { left: 0, top: 0, right: -100000, bottom: -100000 },
    stops: [
      { position: 0, color: { kind: "rgb", value: "FF0000" } },
      { position: 100000, color: { kind: "rgb", value: "0000FF" } },
    ],
  };
  const shape = createShape("paint", "rect", createFrame(0, 0, deck.slideSize.cx, deck.slideSize.cy), { fill, line: { kind: "none" } });
  const slide = createSlide("s", [shape]);
  deck.slides.push(slide);
  const pixels = async () =>
    PNG.sync.read(
      Buffer.from(
        await page.evaluate(
          async (deck) =>
            Array.from(await (window as unknown as { gradientPng: typeof renderSlidePng }).gradientPng(deck, "s", { width: 200 })),
          deck,
        ),
      ),
    );
  for (const mode of ["shape", "background"] as const) {
    slide.elements = mode === "shape" ? [shape] : [];
    slide.background = mode === "background" ? fill : { kind: "none" };
    // The expected levels were read from a PNG of PowerPoint, where a gradient from red to blue is 1200 px wide.
    // With a reference rectangle of twice the width, the right edge reaches only 50% of the gradient.
    let png = await pixels();
    for (const [x, red, blue] of [
      [10, 254, 26],
      [80, 243, 89],
      [180, 199, 172],
    ] as const) {
      const offset = (50 * 200 + x) * 4;
      assert.ok(Math.abs(png.data[offset]! - red) <= 2, `${mode}: red with a reference rectangle of twice the size`);
      assert.ok(Math.abs(png.data[offset + 2]! - blue) <= 2, `${mode}: blue with a reference rectangle of twice the size`);
    }
    fill.tileRect = { left: 10000, top: 0, right: 65000, bottom: 0 };
    fill.flip = "x";
    png = await pixels();
    // The tiles are 50 px wide. These places lie at 21% of the gradient and, in a flipped tile, at 79%.
    for (const [x, blue] of [
      [30, 92],
      [80, 242],
      [130, 92],
      [180, 242],
    ] as const)
      assert.ok(Math.abs(png.data[(50 * 200 + x) * 4 + 2]! - blue) <= 2, `${mode}: flipped tiles`);
    fill.tileRect = { left: 0, top: 0, right: -100000, bottom: -100000 };
    delete fill.flip;
    // 実資料のcircle + fillToRect(l=t=100000)も、2倍の実寸の右下を焦点にする。
    fill.path = { kind: "circle", focus: { left: 100000, top: 100000, right: 0, bottom: 0 } };
    png = await pixels();
    // The line from the focus (400, 200) through the pixel to the circle around (200, 100) puts the pixel at 64%.
    assert.ok(Math.abs(png.data[(60 * 200 + 150) * 4 + 2]! - 220) <= 2, `${mode}: a focus at the corner of the full size`);
    delete fill.path;
  }
  slide.elements = [shape];
  slide.background = { kind: "none" };
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  await page.evaluate(() => window.playground.canvas.select(["paint"]));
  const state = () => page.evaluate(() => window.playground.canvas.editor.drawingDeck());
  const before = await state();
  // The color popover has no field for the range of the gradient, and keeps it when another value changes.
  const range = structuredClone(fill.tileRect);
  assert.ok(range);
  await openColor(page, "塗りの色");
  const opacity = page.locator(".pg-color-picker").getByLabel("分岐点の不透明度(%)", { exact: true });
  await opacity.fill("50");
  await opacity.press("Enter");
  await page.keyboard.press("Escape");
  await settled(page);
  const changed = await state();
  const after = (changed.slides[0]!.elements[0] as ShapeElement).fill as typeof fill;
  assert.equal(after.stops[0]!.color.alpha, 50000);
  assert.deepEqual(after.tileRect, range);
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.deepEqual(await state(), before);
  const exported = await exportPptx(changed),
    back = importPptx(exported.data);
  assert.deepEqual(exported.diagnostics, []);
  assert.deepEqual(back.diagnostics, []);
  assert.deepEqual((back.deck.slides[0]!.elements[0] as ShapeElement).fill, (changed.slides[0]!.elements[0] as ShapeElement).fill);
  mkdirSync("out", { recursive: true });
  writeFileSync("out/gradient-tile.pptx", exported.data);
});
