import assert from "node:assert/strict";
import { build } from "esbuild";
import { PNG } from "pngjs";
import { createEmptyDeck, createFrame, createShape, createSlide, type Fill } from "../../../packages/extension-office/src/model.ts";
import type { renderSlidePng } from "../../../packages/renderer/src/adapter.ts";
import { test } from "../../playwright/fixtures.ts";

test("image-tile-check", async ({ page }) => {
  const bundle = await build({
    stdin: {
      contents:
        'import { renderSlidePng } from "./packages/renderer/src/adapter.ts"; import { officeRenderOptions } from "./tests/fixtures/office-render-options.ts"; window.renderPng = (deck, id, options) => renderSlidePng(deck, id, officeRenderOptions(options));',
      resolveDir: process.cwd(),
    },
    bundle: true,
    write: false,
    format: "iife",
    platform: "browser",
  });
  await page.setContent("<!doctype html><body></body>");
  await page.addScriptTag({ content: bundle.outputFiles[0]!.text });
  // 幅2画素の赤・青を独立した期待値にする。伸張表示ではこの反復にならない。
  const source = new PNG({ width: 2, height: 2 });
  source.data.set([255, 0, 0, 255, 0, 0, 255, 255, 0, 255, 0, 255, 255, 255, 0, 255]);
  const url = `data:image/png;base64,${PNG.sync.write(source).toString("base64")}`;
  const deck = createEmptyDeck();
  deck.slideSize = { cx: 100 * 9525, cy: 100 * 9525 };
  deck.assets.push({ id: "image", kind: "image", mimeType: "image/png", uri: "image", pixelWidth: 2, pixelHeight: 2 });
  const fill: Extract<Fill, { kind: "image" }> = {
    kind: "image",
    assetId: "image",
    crop: { left: 0, top: 0, right: 0, bottom: 0 },
    alpha: 50000,
    tile: { x: 0, y: 0, scaleX: 100000, scaleY: 100000, alignment: "tl", flip: "none" },
  };
  const slide = createSlide("s", [
    createShape("paint", "rect", createFrame(0, 0, deck.slideSize.cx, deck.slideSize.cy), { fill, line: { kind: "none" } }),
  ]);
  slide.background = { kind: "none" };
  deck.slides.push(slide);
  async function pixels() {
    const bytes = await page.evaluate(
      async ({ deck, url }) =>
        Array.from(
          await (window as unknown as { renderPng: typeof renderSlidePng }).renderPng(deck, "s", {
            width: 100,
            resolveAssetUrl: () => url,
          }),
        ),
      { deck, url },
    );
    return PNG.sync.read(Buffer.from(bytes));
  }
  for (const flip of ["none", "x", "y", "xy"] as const) {
    fill.tile!.flip = flip;
    const shape = slide.elements[0]!;
    for (const mode of ["shape", "background"] as const) {
      slide.elements = mode === "shape" ? [shape] : [];
      slide.background = mode === "background" ? fill : { kind: "none" };
      const png = await pixels();
      for (let y = 10; y < 90; y++)
        for (let x = 10; x < 90; x++) {
          const column = flip.includes("x") ? Math.min(x % 4, 3 - (x % 4)) : x % 2;
          const row = flip.includes("y") ? Math.min(y % 4, 3 - (y % 4)) : y % 2;
          const expected = [
            [255, 0, 0, 128],
            [0, 0, 255, 128],
            [0, 255, 0, 128],
            [255, 255, 0, 128],
          ][row * 2 + column]!;
          const offset = (y * png.width + x) * 4;
          for (const [c, value] of expected.entries())
            assert.ok(
              Math.abs(png.data[offset + c]! - value) <= 2,
              `${mode}/${flip}/${x}: ${[...png.data.slice(offset, offset + 4)]} expected ${expected}`,
            );
        }
    }
    slide.elements = [shape];
    slide.background = { kind: "none" };
  }
});
