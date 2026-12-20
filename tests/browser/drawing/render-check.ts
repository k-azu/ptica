import assert from "node:assert/strict";
import { mkdirSync, writeFileSync } from "node:fs";
import { isChartElement } from "@ptica/extension-chart";
import { build } from "esbuild";
import { PNG } from "pngjs";
import {
  createEmptyDeck,
  createFrame,
  createLine,
  createParagraph,
  createSlide,
  createTable,
  createTextBody,
  createTextRun,
  type Deck,
  points,
} from "../../../packages/extension-office/src/model.ts";
import { bubbleDeck } from "../../../packages/ooxml/examples/bubble-deck.ts";
import { chartDeck } from "../../../packages/ooxml/examples/chart-deck.ts";
import type { renderSlide, renderSlidePng } from "../../../packages/renderer/src/adapter.ts";
import { checkArgs, measurementFonts, test } from "../../playwright/fixtures.ts";
import * as fonts from "../../visual/fonts-deck.ts";
import * as gradients from "../../visual/gradients-deck.ts";
import * as media from "../../visual/media-deck.ts";
import * as regression from "../../visual/regression-deck.ts";

test.use({
  viewport: { width: 1280, height: 800 },
  launchOptions: measurementFonts,
});

test("render-check", async ({ context }) => {
  interface RenderWindow extends Window {
    renderer: { renderSlide: typeof renderSlide; renderSlidePng: typeof renderSlidePng };
  }
  const deck = createEmptyDeck();
  const slide = createSlide("dense");
  const table = createTable("table", createFrame(300000, 300000, 11000000, 5800000), 10, 8);
  for (const [i, cell] of table.cells.entries())
    cell.text = createTextBody([createParagraph([createTextRun(`項目 ${i + 1}。`, { size: 1400 })])]);
  slide.elements.push(table);
  deck.slides.push(slide);
  const bundle = await build({
    stdin: {
      contents: `import { renderSlide, renderSlidePng } from "./packages/renderer/src/adapter.ts";
        import { officeRenderOptions } from "./tests/fixtures/office-render-options.ts";
        window.renderer = {
          renderSlide: (deck, slide, options) => renderSlide(deck, slide, officeRenderOptions(options)),
          renderSlidePng: (deck, id, options) => renderSlidePng(deck, id, officeRenderOptions(options)),
        };`,
      resolveDir: process.cwd(),
    },
    bundle: true,
    write: false,
    format: "iife",
    platform: "browser",
  });

  const page = await context.newPage();
  await page.setContent('<!doctype html><html lang="ja"><style>body{margin:0}</style><main></main></html>');
  await page.addScriptTag({ content: bundle.outputFiles[0]!.text });
  await page.evaluate(() => {
    for (let i = 0; i < 2000; i++) document.body.style.setProperty(`--host-theme-${i}`, "#123456");
    const style = document.createElement("style");
    style.textContent = ".cx-p span { color: var(--host-theme-0) !important; }";
    document.head.append(style);
  });
  async function verify(input: Deck, slideId: string, images: Record<string, Uint8Array> = {}, label = slideId, checkFull = false) {
    const urls = Object.fromEntries(
      input.assets.map((a) => [a.id, `data:${a.mimeType};base64,${Buffer.from(images[a.id]!).toString("base64")}`]),
    );
    const result = await page.evaluate(
      async ({ deck, slideId, urls }) => {
        const { renderer } = window as unknown as RenderWindow;
        const options = { width: 960, resolveAssetUrl: (asset: { id: string }) => urls[asset.id]! };
        const node = renderer.renderSlide(deck, deck.slides.find((s) => s.id === slideId)!, options).element;
        document.querySelector("main")!.replaceChildren(node);
        await document.fonts.ready;
        for (const image of node.querySelectorAll("img")) await image.decode();
        const start = performance.now();
        const png = await renderer.renderSlidePng(deck, slideId, options);
        return { ms: performance.now() - start, png: Array.from(png) };
      },
      { deck: input, slideId, urls },
    );
    const actual = PNG.sync.read(Buffer.from(result.png)),
      reference = PNG.sync.read(await page.locator("main .cx-slide").screenshot());
    assert.equal(actual.width, reference.width);
    assert.equal(actual.height, reference.height);
    let changed = 0,
      totalDifference = 0;
    for (let j = 0; j < actual.data.length; j += 4) {
      // 白背景に合成した差を255倍の整数で足し、加算順による丸め誤差を判定に混ぜない。
      const alpha = actual.data[j + 3]!;
      let difference = 0;
      for (let c = 0; c < 3; c++) difference += Math.abs(actual.data[j + c]! * alpha + 255 * (255 - alpha) - reference.data[j + c]! * 255);
      totalDifference += difference;
      if (difference > 30 * 255) changed++;
    }
    if (changed / (actual.width * actual.height) >= 0.02) {
      mkdirSync("out/render-check", { recursive: true });
      writeFileSync(`out/render-check/${label}-actual.png`, Buffer.from(result.png));
      writeFileSync(`out/render-check/${label}-reference.png`, PNG.sync.write(reference));
    }
    assert.ok(changed / (actual.width * actual.height) < 0.02, `${label}: PNGと画面の差 ${changed}`);
    if (checkFull) {
      const full = await page.evaluate(
        async ({ deck, slideId, urls }) => {
          const style = document.createElement("style");
          document.head.append(style);
          Object.defineProperty(style.sheet!, "cssRules", {
            get() {
              throw new DOMException("全計算値との比較", "SecurityError");
            },
          });
          try {
            return Array.from(
              await (window as unknown as RenderWindow).renderer.renderSlidePng(deck, slideId, {
                width: 960,
                resolveAssetUrl: (asset) => urls[asset.id]!,
              }),
            );
          } finally {
            style.remove();
          }
        },
        { deck: input, slideId, urls },
      );
      const fullPixels = PNG.sync.read(Buffer.from(full));
      let fullDifference = 0;
      for (let i = 0; i < fullPixels.data.length; i += 4) {
        const alpha = fullPixels.data[i + 3]!;
        for (let c = 0; c < 3; c++)
          fullDifference += Math.abs(fullPixels.data[i + c]! * alpha + 255 * (255 - alpha) - reference.data[i + c]! * 255);
      }
      if (totalDifference > fullDifference) {
        mkdirSync("out/render-check", { recursive: true });
        writeFileSync(`out/render-check/${label}-fast.png`, Buffer.from(result.png));
        writeFileSync(`out/render-check/${label}-full.png`, Buffer.from(full));
        writeFileSync(`out/render-check/${label}-screen.png`, PNG.sync.write(reference));
      }
      assert.ok(totalDifference <= fullDifference, `${label}: 画面との差を増やさない（高速 ${totalDifference} / 従来 ${fullDifference}）`);
    }
    return { ...result, pixels: actual.data };
  }
  const arrows = createEmptyDeck();
  const line = createLine("both", { x: points(40), y: points(40) }, { x: points(180), y: points(40) });
  assert.ok(line.line.kind === "solid");
  line.line.width = points(6);
  line.line.color = { kind: "rgb", value: "000000" };
  line.line.headEnd = { type: "arrow", length: "lg", width: "lg" };
  line.line.tailEnd = { type: "triangle", length: "lg", width: "lg" };
  arrows.slides.push(createSlide("arrows", [line]));
  const arrowPixels = (await verify(arrows, "arrows")).pixels;
  const ink = (x: number, y: number) => {
    const offset = (y * 960 + x) * 4;
    return (arrowPixels[offset + 3]! * (255 - arrowPixels[offset]!)) / 255;
  };
  for (const x of [41, 178]) {
    assert.ok(ink(x, 40) > 100, "矢先は端点まで続く");
    assert.ok(ink(x, 42) < 30, "矢先の斜辺から軸線の平らな端が突き出さない");
  }
  assert.ok(ink(100, 42) > 200, "両端を尖らせても途中の軸線は元の太さを保つ");
  const times: number[] = [];
  for (let i = 0; i < 3; i++) times.push((await verify(deck, "dense")).ms);
  console.log(`80セルのPNG出力: ${times.map((ms) => Math.round(ms)).join(" / ")} ms`);
  if (checkArgs().includes("--assert")) assert.ok(Math.max(...times) < 500, "80セルのPNG出力が500ms以内に完了する");
  let count = 0;
  const bubbles = bubbleDeck();
  for (const element of bubbles.slides[0]!.elements)
    if (isChartElement(element))
      for (const series of element.data.series) {
        series.bubble3D = true;
        series.color.alpha = 50000;
      }
  for (const fixture of [fonts, media, regression, gradients, { deck: chartDeck(), images: {} }, { deck: bubbles, images: {} }])
    for (const slide of fixture.deck.slides) {
      if (process.env.RENDER_CASE && slide.id !== process.env.RENDER_CASE) continue;
      await verify(fixture.deck, slide.id, fixture.images, slide.id, true);
      count++;
    }
  console.log(`フォント・句読点・結合表・画像・グループ・グラフ・グラデーション ${count}枚の画面比較: 合格`);

  const custom = await page.addStyleTag({
    content:
      "body{font-weight:600;direction:rtl} .cx-p{font-size:99px;line-height:99px} @media(min-width:1px){.cx-p span{letter-spacing:0.2px!important}} .cx-lines{--offset:0.5px;transform:translateY(var(--offset))!important}",
  });
  await verify(deck, "dense", {}, "external-css");
  await custom.evaluate((el) => el.parentNode?.removeChild(el));
  // allは省略できないので、全計算値の固定へ戻す。
  const all = await page.addStyleTag({ content: ".cx-slide{all:revert}" });
  await verify(deck, "dense", {}, "all-fallback");
  await all.evaluate((el) => el.parentNode?.removeChild(el));
  const inaccessible = await page.addStyleTag({ content: ".cx-p span{letter-spacing:0.1px!important}" });
  await inaccessible.evaluate((el) =>
    Object.defineProperty((el as HTMLStyleElement).sheet!, "cssRules", {
      get() {
        throw new DOMException("CSSを読めません", "SecurityError");
      },
    }),
  );
  await verify(deck, "dense", {}, "unreadable-css");
  await inaccessible.evaluate((el) => el.parentNode?.removeChild(el));
  const keyframes = await page.addStyleTag({ content: "@keyframes host-animation{from{opacity:0}to{opacity:1}}" });
  await verify(deck, "dense", {}, "keyframes-fallback");
  await keyframes.evaluate((el) => el.parentNode?.removeChild(el));

  const transparent = structuredClone(deck);
  transparent.slides[0]!.background = { kind: "none" };
  const translucentTable = transparent.slides[0]!.elements[0]!;
  if (translucentTable.type === "table")
    translucentTable.cells[0]!.fill = { kind: "solid", color: { kind: "rgb", value: "7F3311", alpha: 33000 } };
  const worker = await verify(transparent, "dense", {}, "worker");
  const originalWorker = await page.evaluateHandle(() => window.Worker);
  await page.evaluate(() => Object.defineProperty(window, "Worker", { value: undefined, configurable: true }));
  const fallback = await verify(transparent, "dense", {}, "no-worker");
  assert.deepEqual(worker.pixels, fallback.pixels, "Workerと従来方式のRGBAが一致する");
  await page.evaluate((Worker) => Object.defineProperty(window, "Worker", { value: Worker, configurable: true }), originalWorker);
  await originalWorker.dispose();
  await page.evaluate(() => {
    const meta = document.createElement("meta");
    meta.httpEquiv = "Content-Security-Policy";
    meta.content = "worker-src 'none'";
    document.head.append(meta);
  });
  const blocked = await verify(transparent, "dense", {}, "blocked-worker");
  assert.deepEqual(worker.pixels, blocked.pixels, "CSPでWorkerを禁止しても同じPNGを出力する");
  console.log("外部CSS・読み取り不可CSS・透明度・Worker非対応/CSPの代替処理: 合格");
});
