import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { build } from "esbuild";
import { PNG } from "pngjs";
import {
  createEmptyDeck,
  createFrame,
  createShape,
  createSlide,
  createTable,
  type Fill,
} from "../../../packages/extension-office/src/model.ts";
import type { renderSlidePng } from "../../../packages/renderer/src/adapter.ts";
import { test } from "../../playwright/fixtures.ts";
import { comparePixels } from "../../visual/compare.ts";
import { deck as referenceDeck } from "../../visual/gradients-deck.ts";

// 三角形への分割方法とは独立した、矩形・菱形の色位置と透明度の検査。
test("path-gradient-check", async ({ page }) => {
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
  await page.setContent("<!doctype html><html><body></body></html>");
  await page.addScriptTag({ content: bundle.outputFiles[0]!.text });
  const deck = createEmptyDeck();
  deck.slideSize = { cx: 200 * 9525, cy: 100 * 9525 };
  const fill: Extract<Fill, { kind: "gradient" }> = {
    kind: "gradient",
    angle: 0,
    scaled: true,
    stops: [
      { position: 0, color: { kind: "rgb", value: "FF0000", alpha: 50000 } },
      { position: 50000, color: { kind: "rgb", value: "00FF00", alpha: 50000 } },
      { position: 100000, color: { kind: "rgb", value: "0000FF", alpha: 50000 } },
    ],
    path: { kind: "rect", focus: { left: 50000, top: 50000, right: 50000, bottom: 50000 } },
  };
  const slide = createSlide("gradient");
  slide.background = { kind: "none" };
  deck.slides.push(slide);
  const shape = createShape("paint", "rect", createFrame(0, 0, deck.slideSize.cx, deck.slideSize.cy), { fill, line: { kind: "none" } });
  slide.elements.push(shape);
  async function pixels() {
    const bytes = await page.evaluate(
      async (deck) =>
        Array.from(await (window as unknown as { renderPng: typeof renderSlidePng }).renderPng(deck, "gradient", { width: 200 })),
      deck,
    );
    return PNG.sync.read(Buffer.from(bytes));
  }
  function colorAt(png: PNG, x: number, y: number, t: number) {
    const offset = (y * png.width + x) * 4;
    const expected = [255 * Math.max(0, 1 - 2 * t), 255 * (1 - Math.abs(2 * t - 1)), 255 * Math.max(0, 2 * t - 1), 128];
    for (const [channel, value] of expected.entries())
      assert.ok(
        Math.abs(png.data[offset + channel]! - value) <= 3,
        `(${x},${y})色位置${t}: ${[...png.data.slice(offset, offset + 4)]} / ${expected}`,
      );
  }
  function rectangle(png: PNG, left: number, top: number, right: number, bottom: number) {
    for (let y = 1; y < 99; y++)
      for (let x = 1; x < 199; x++) {
        const t = Math.max(
          0,
          left ? (left - x - 0.5) / left : 0,
          right < 200 ? (x + 0.5 - right) / (200 - right) : 0,
          top ? (top - y - 0.5) / top : 0,
          bottom < 100 ? (y + 0.5 - bottom) / (100 - bottom) : 0,
        );
        colorAt(png, x, y, t);
      }
  }
  rectangle(await pixels(), 100, 50, 100, 50);
  fill.path!.focus = { left: 25000, top: 25000, right: 25000, bottom: 25000 };
  rectangle(await pixels(), 50, 25, 150, 75);
  fill.path!.focus = { left: 0, top: 0, right: 100000, bottom: 100000 };
  rectangle(await pixels(), 0, 0, 0, 0);
  fill.path!.focus = { left: 50000, top: 20000, right: 50000, bottom: 20000 };
  rectangle(await pixels(), 100, 20, 100, 80);
  fill.path!.focus = { left: 20000, top: 50000, right: 20000, bottom: 50000 };
  rectangle(await pixels(), 40, 50, 160, 50);
  fill.path!.focus = { left: 0, top: 0, right: 0, bottom: 0 };
  rectangle(await pixels(), 0, 0, 200, 100);
  fill.path!.focus = { left: 50000, top: 50000, right: 50000, bottom: 50000 };
  fill.path!.kind = "shape";
  shape.geometry = "diamond";
  const diamond = await pixels();
  for (let y = 10; y < 90; y += 5)
    for (let x = 10; x < 190; x += 5) {
      const t = Math.abs((x + 0.5 - 100) / 100) + Math.abs((y + 0.5 - 50) / 50);
      if (t < 0.95) colorAt(diamond, x, y, t);
    }
  shape.geometry = "rect";
  const svg = await pixels();
  slide.elements = [];
  slide.background = fill;
  const css = await pixels();
  assert.deepEqual(css.data, svg.data, "背景とSVG図形で同じRGBAを描く");
  slide.background = { kind: "none" };
  const table = createTable("cell", createFrame(0, 0, deck.slideSize.cx, deck.slideSize.cy), 1, 1);
  table.cells[0]!.fill = fill;
  slide.elements = [table];
  const cell = await pixels();
  for (const [x, y] of [
    [20, 50],
    [100, 25],
    [100, 50],
    [100, 75],
    [180, 50],
  ]) {
    const offset = (y! * 200 + x!) * 4;
    assert.deepEqual(cell.data.slice(offset, offset + 4), svg.data.slice(offset, offset + 4), "表セルの塗りも図形と一致する");
  }
  slide.elements = [shape];
  fill.path!.focus = { left: 25000, top: 25000, right: 25000, bottom: 25000 };
  fill.stops = [
    { position: 0, color: { kind: "rgb", value: "FF0000", alpha: 50000 } },
    { position: 0, color: { kind: "rgb", value: "0000FF", alpha: 50000 } },
    { position: 100000, color: { kind: "rgb", value: "0000FF", alpha: 50000 } },
  ];
  const hard = await pixels();
  for (let y = 1; y < 99; y++) for (let x = 1; x < 199; x++) colorAt(hard, x, y, 1);
  fill.path!.focus = { left: 50000, top: 50000, right: 50000, bottom: 50000 };
  fill.stops = [
    { position: 0, color: { kind: "rgb", value: "FF0000", alpha: 0 } },
    { position: 50000, color: { kind: "rgb", value: "00FF00", alpha: 50000 } },
    { position: 100000, color: { kind: "rgb", value: "0000FF", alpha: 100000 } },
  ];
  const varyingAlpha = await pixels();
  for (let y = 1; y < 99; y++)
    for (let x = 1; x < 199; x++) {
      const t = Math.max(Math.abs((x + 0.5 - 100) / 100), Math.abs((y + 0.5 - 50) / 50));
      assert.ok(Math.abs(varyingAlpha.data[(y * 200 + x) * 4 + 3]! - 255 * t) <= 1, "不透明度を色位置に沿って補間する");
    }
  const color = { kind: "rgb", value: "FF0000", alpha: 50000 } as const;
  fill.stops = [
    { position: 0, color },
    { position: 100000, color },
  ];
  const focuses = [
    ...[0, 25000, 50000, 75000, 100000].flatMap((left) =>
      [0, 25000, 50000, 75000, 100000].map((top) => ({ left, top, right: 100000 - left, bottom: 100000 - top })),
    ),
    { left: 0, top: 0, right: 50000, bottom: 50000 },
    { left: 25000, top: 25000, right: 25000, bottom: 25000 },
    { left: 0, top: 0, right: 0, bottom: 0 },
    { left: 50000, top: 0, right: 50000, bottom: 0 },
    { left: 0, top: 50000, right: 0, bottom: 50000 },
  ];
  for (const geometry of ["star5", "chevron", "diamond"] as const) {
    shape.geometry = geometry;
    shape.fill = { kind: "solid", color };
    const solid = await pixels();
    shape.fill = fill;
    for (const focus of focuses) {
      fill.path!.focus = focus;
      const gradient = await pixels();
      for (let i = 0; i < solid.data.length; i += 4) {
        // 輪郭の平滑化は除外し、単色塗りで完全に内側となる画素を照合する。
        if (solid.data[i + 3] !== 128) continue;
        for (let channel = 0; channel < 4; channel++) {
          // 半透明のRGBはPNGへの変換で丸め誤差が拡大するため、乗算済みの8bit値で照合する。
          const actual = Math.round((gradient.data[i + channel]! * (channel === 3 ? 255 : gradient.data[i + 3]!)) / 255);
          const expected = Math.round((solid.data[i + channel]! * (channel === 3 ? 255 : solid.data[i + 3]!)) / 255);
          assert.ok(
            Math.abs(actual - expected) <= 1,
            `${geometry} 焦点${JSON.stringify(focus)} (${(i / 4) % 200},${Math.floor(i / 800)}): ${[...gradient.data.slice(i, i + 4)]} / ${[...solid.data.slice(i, i + 4)]}`,
          );
        }
      }
    }
  }
  // 同じPPTXでもPDF出力は焦点の面・透明度を変える。画面は直接PNGを基準にする。
  // 旧PDF資料・採取点は残し、その全採取座標を直接PNGの回帰にも含める。
  for (const name of ["gradient-shapes-native.json"]) {
    const reference = JSON.parse(readFileSync(new URL(`../../visual/fixtures/${name}`, import.meta.url), "utf8")) as {
      width: number;
      cases: { page: number; slideId: string; samples: [number, number, number, number, number, number][] }[];
    };
    for (const sample of reference.cases) {
      const bytes = await page.evaluate(
        async ({ deck, slideId, width }) =>
          Array.from(await (window as unknown as { renderPng: typeof renderSlidePng }).renderPng(deck, slideId, { width })),
        { deck: referenceDeck, slideId: sample.slideId, width: reference.width },
      );
      const png = PNG.sync.read(Buffer.from(bytes));
      for (const [x, y, ...rgba] of sample.samples) {
        const offset = (y * png.width + x) * 4;
        const actual = new PNG({ width: 1, height: 1 });
        const expected = new PNG({ width: 1, height: 1 });
        // PowerPointのPNGは白い背景に合成されるため、こちらも白に重ねて比較する。
        const alpha = png.data[offset + 3]! / 255;
        for (let channel = 0; channel < 3; channel++)
          actual.data[channel] = Math.round(png.data[offset + channel]! * alpha + 255 * (1 - alpha));
        actual.data[3] = 255;
        expected.data.set(rgba);
        // 色差はvisualと同じ基準で照合する。採取点は動かさず、近傍の探索もしない。
        assert.equal(
          comparePixels(actual, expected).ratio,
          0,
          `PowerPoint PNG ${sample.page}ページ (${x},${y}): ${[...actual.data]} / ${rgba}`,
        );
      }
    }
  }
  console.log("矩形・菱形・透明度・凹形状の均一なRGBA・PowerPoint直接PNGの焦点と曲線: 合格");
});
