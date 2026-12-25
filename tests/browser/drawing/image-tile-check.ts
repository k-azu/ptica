import assert from "node:assert/strict";
import { createEmptyDeck, createFrame, createShape, createSlide, createTable, type Fill } from "@ptica/extension-office/model";
import type { renderSlidePng } from "@ptica/renderer/adapter";
import { build } from "esbuild";
import { expect } from "playwright/test";
import { PNG } from "pngjs";
import { serverURL, test } from "../../playwright/fixtures.ts";

test("image-tile-check", async ({ page }) => {
  const bundle = await build({
    stdin: {
      contents:
        'import { renderSlidePng } from "@ptica/renderer/adapter"; import { officeRenderOptions } from "./tests/fixtures/office-render-options.ts"; window.renderPng = (deck, id, options) => renderSlidePng(deck, id, officeRenderOptions(options));',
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

test("shows the picture of a fill in the editor, whose pictures have blob: URLs", async ({ page }) => {
  await page.goto(serverURL("playground").replace("?zoom=actual", ""));
  const blue = new PNG({ width: 2, height: 2 });
  for (let i = 0; i < blue.data.length; i += 4) blue.data.set([0, 0, 255, 255], i);
  const deck = createEmptyDeck();
  deck.assets.push({ id: "blue", kind: "image", mimeType: "image/png", uri: "asset:blue", pixelWidth: 2, pixelHeight: 2 });
  const fill: Fill = { kind: "image", assetId: "blue", crop: { left: 0, top: 0, right: 0, bottom: 0 } };
  const tile = { x: 0, y: 0, scaleX: 1000000, scaleY: 1000000, alignment: "tl", flip: "x" } as const;
  const at = (x: number) => createFrame(x, 2000000, 1800000, 1800000);
  const table = createTable("cell", at(8000000), 1, 1);
  table.cells[0]!.fill = { ...fill, alpha: 50000 };
  const slide = createSlide("s", [
    createShape("stretched", "rect", at(1000000), { fill, line: { kind: "none" } }),
    createShape("tiled", "rect", at(4500000), { fill: { ...fill, tile }, line: { kind: "none" } }),
    table,
  ]);
  slide.background = { ...fill, alpha: 20000 };
  deck.slides = [slide];
  await page.evaluate(({ deck, bytes }) => window.playground.replaceDocument(deck, { blue: Uint8Array.from(bytes) }), {
    deck,
    bytes: [...PNG.sync.write(blue)],
  });
  /** The share of blue in percent, which the gray behind a translucent picture leaves alone. */
  const blues = async () => {
    const shot = PNG.sync.read(await page.screenshot());
    const blueAt = (x: number, y: number) => {
      const at = (Math.round(y) * shot.width + Math.round(x)) * 4;
      return Math.round((shot.data[at + 2]! - shot.data[at]!) / 25.5) * 10;
    };
    const found: Record<string, number> = {};
    for (const id of ["stretched", "tiled", "cell"]) {
      const box = (await page.locator(`.pg-stage [data-element-id="${id}"]`).first().boundingBox())!;
      found[id] = blueAt(box.x + box.width / 2, box.y + box.height / 2);
      if (id === "stretched") found.background = blueAt(box.x + box.width / 2, box.y - 20);
    }
    return found;
  };
  // Half of the cell is its own picture, and the background shows through the other half.
  await expect.poll(blues).toEqual({ stretched: 100, tiled: 100, background: 20, cell: 60 });
});
