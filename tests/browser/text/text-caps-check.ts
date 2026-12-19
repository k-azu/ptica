import assert from "node:assert/strict";
import { mkdirSync, writeFileSync } from "node:fs";
import { build } from "esbuild";
import { PNG } from "pngjs";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type Deck,
  type ShapeElement,
} from "../../../packages/extension-office/src/model.ts";
import type { renderSlidePng } from "../../../packages/renderer/src/adapter.ts";
import { exportPptx, importPptx } from "../../fixtures/office-sdk.ts";
import { setEditorProperty } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1500, height: 1000 } });
test("text-caps-check", async ({ page }) => {
  const errors: string[] = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.goto(serverURL("playground"));
  await page.waitForFunction(() => !!window.playground);
  const bundle = await build({
    stdin: {
      contents:
        'import { renderSlidePng } from "./packages/renderer/src/adapter.ts"; import { officeRenderOptions } from "./tests/fixtures/office-render-options.ts"; window.capsPng = (deck, id, options) => renderSlidePng(deck, id, officeRenderOptions(options));',
      resolveDir: process.cwd(),
    },
    bundle: true,
    write: false,
    format: "iife",
    platform: "browser",
  });
  await page.addScriptTag({ content: bundle.outputFiles[0]!.text });
  const deck = createEmptyDeck();
  deck.slideSize = { cx: 400 * 9525, cy: 180 * 9525 };
  const shape = createTextBox(
    "text",
    createFrame(20 * 9525, 20 * 9525, 360 * 9525, 140 * 9525),
    createTextBody([createParagraph([createTextRun("Abc", { size: 6000, caps: "all" })])], {
      insets: { left: 0, top: 0, right: 0, bottom: 0 },
    }),
  );
  deck.slides.push(createSlide("s", [shape]));
  deck.slides[0]!.background = { kind: "none" };
  const pixels = async (model: Deck) =>
    PNG.sync.read(
      Buffer.from(
        await page.evaluate(
          async (deck) => Array.from(await (window as unknown as { capsPng: typeof renderSlidePng }).capsPng(deck, "s", { width: 400 })),
          model,
        ),
      ),
    );
  const capitalized = await pixels(deck),
    reference = structuredClone(deck);
  const referenceRun = (reference.slides[0]!.elements[0] as ShapeElement).text!.paragraphs[0]!.inlines[0]!;
  assert.ok(referenceRun.type === "text");
  referenceRun.text = "ABC";
  referenceRun.style.caps = "none";
  assert.ok(capitalized.data.equals((await pixels(reference)).data), "大文字表示は原文字を大文字へ変えた独立した描画と一致する");
  const turkish = structuredClone(deck),
    turkishRun = (turkish.slides[0]!.elements[0] as ShapeElement).text!.paragraphs[0]!.inlines[0]!;
  assert.ok(turkishRun.type === "text");
  turkishRun.text = "i";
  turkishRun.style.lang = "tr-TR";
  const localized = await pixels(turkish);
  turkishRun.text = "İ";
  turkishRun.style.caps = "none";
  assert.ok(localized.data.equals((await pixels(turkish)).data), "大文字変換はランの言語に従う");
  const small = structuredClone(deck),
    smallRun = (small.slides[0]!.elements[0] as ShapeElement).text!.paragraphs[0]!.inlines[0]!;
  assert.ok(smallRun.type === "text");
  smallRun.text = "b B";
  smallRun.style.caps = "small";
  const image = await pixels(small),
    parts: { top: number; bottom: number }[] = [];
  let current: { top: number; bottom: number } | undefined;
  for (let x = 0; x < image.width; x++) {
    const ys = Array.from({ length: image.height }, (_, y) => y).filter((y) => image.data[(y * image.width + x) * 4 + 3]! > 16);
    if (!ys.length) {
      current = undefined;
      continue;
    }
    if (!current) {
      current = { top: image.height, bottom: 0 };
      parts.push(current);
    }
    current.top = Math.min(current.top, ...ys);
    current.bottom = Math.max(current.bottom, ...ys);
  }
  assert.equal(parts.length, 2);
  assert.ok(parts[0]!.bottom - parts[0]!.top < parts[1]!.bottom - parts[1]!.top, "小型大文字では小文字の字形だけ小さくする");
  assert.ok(
    Math.abs((parts[0]!.bottom - parts[0]!.top) / (parts[1]!.bottom - parts[1]!.top) - 0.8) < 0.03,
    "PowerPointと同じ80%の大文字にする",
  );
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  await page.evaluate(() => window.playground.canvas.select(["text"]));
  const state = () => page.evaluate(() => window.playground.canvas.editor.deck);
  const before = await state();
  await setEditorProperty(page, "大文字・小型大文字", "small");
  const changed = await state(),
    run = (changed.slides[0]!.elements[0] as ShapeElement).text!.paragraphs[0]!.inlines[0]!;
  assert.equal(run.style.caps, "small");
  assert.ok(run.type === "text");
  assert.equal(run.text, "Abc");
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.deepEqual(await state(), before);
  const exported = await exportPptx(changed),
    back = importPptx(exported.data);
  assert.deepEqual(exported.diagnostics, []);
  assert.deepEqual(back.diagnostics, []);
  assert.equal((back.deck.slides[0]!.elements[0] as ShapeElement).text!.paragraphs[0]!.inlines[0]!.style.caps, "small");
  mkdirSync("out", { recursive: true });
  writeFileSync("out/text-caps.pptx", exported.data);
  assert.deepEqual(errors, []);
});
