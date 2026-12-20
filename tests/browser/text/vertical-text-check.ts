import assert from "node:assert/strict";
import { mkdirSync, writeFileSync } from "node:fs";
import { build } from "esbuild";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  type inspectSlide,
  type ShapeElement,
  type TableElement,
  TEXT_VERTICAL_MODES,
} from "../../../packages/extension-office/src/model.ts";
import type { refreshTextLayout, renderSlide } from "../../../packages/renderer/src/adapter.ts";
import type { measureTextLayout } from "../../../packages/renderer/src/measure.ts";
import type { measureTableCellHeights } from "../../../packages/renderer/src/table-measure.ts";
import type { measureTextBody } from "../../../packages/renderer/src/text-measure.ts";
import { exportPptx, importPptx } from "../../fixtures/office-sdk.ts";
import { setEditorProperty } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1500, height: 1000 } });
for (const vertical of ["vert", "vert270"] as const)
  test(`${vertical}: 和文と欧文の混在する基準線を最大の文字枠に合わせる`, async ({ page }) => {
    await page.setContent("<!doctype html><html><body></body></html>");
    const bundle = await build({
      stdin: {
        contents:
          'import {renderSlide,refreshTextLayout} from "./packages/renderer/src/adapter.ts"; import { officeRenderOptions } from "./tests/fixtures/office-render-options.ts"; window.stackedTools={renderSlide:(deck,slide,options)=>renderSlide(deck,slide,officeRenderOptions(options)),refreshTextLayout};',
        resolveDir: process.cwd(),
      },
      bundle: true,
      write: false,
      format: "iife",
      platform: "browser",
    });
    await page.addScriptTag({ content: bundle.outputFiles[0]!.text });
    const deck = createEmptyDeck();
    deck.theme.fonts.minor = { latin: "Aptos", eastAsian: "IPAGothic" };
    deck.slides.push(
      createSlide("s", [
        createTextBox(
          "t",
          createFrame(0, 0, 200 * 9525, 200 * 9525),
          createTextBody([createParagraph([createTextRun("甲乙丙丁AB", { size: 1800 })])], {
            vertical,
            insets: { left: 0, right: 0, top: 0, bottom: 0 },
          }),
        ),
      ]),
    );
    const result = await page.evaluate(async (deck) => {
      const tools = (
        window as unknown as { stackedTools: { renderSlide: typeof renderSlide; refreshTextLayout: typeof refreshTextLayout } }
      ).stackedTools;
      const fontMetrics = (family: string) =>
        family === "IPAGothic" ? { ascent: 0.8798828125, descent: 0.19580078125 } : { ascent: 1.009765625, descent: 0.27490234375 };
      const node = tools.renderSlide(deck, deck.slides[0]!, { width: 1280, fontMetrics }).element;
      document.body.append(node);
      await document.fonts.ready;
      tools.refreshTextLayout(node);
      const p = node.querySelector<HTMLElement>(".cx-p")!;
      const marker = document.createElement("span");
      Object.assign(marker.style, { display: "inline-block", width: "0", height: "0" });
      p.querySelector(".cx-run")!.prepend(marker);
      const baseline = () => {
        const r = p.getBoundingClientRect(),
          m = marker.getBoundingClientRect();
        return p.style.writingMode === "sideways-rl" ? r.right - m.right : m.left - r.left;
      };
      const before = baseline();
      tools.refreshTextLayout(node);
      const after = baseline();
      marker.remove();
      return { before, after, text: p.textContent!.replaceAll("\u200b", "") };
    }, deck);
    // PowerPointの18pt混在本文の基準線は文字枠の端から約16.8pt。
    assert.ok(Math.abs(result.before - (16.8 * 4) / 3) < 0.4, JSON.stringify(result));
    assert.equal(result.before, result.after, "再計測で基準線を二重に移動しない");
    assert.equal(result.text, "甲乙丙丁AB");
  });

for (const vertical of ["wordArtVert", "wordArtVertRtl"] as const)
  test(`${vertical}: フォント別の文字送り・列幅・折り返しを保つ`, async ({ page }) => {
    await page.setContent('<!doctype html><html><body style="margin:0"></body></html>');
    const bundle = await build({
      stdin: {
        contents:
          'import {renderSlide,refreshTextLayout} from "./packages/renderer/src/adapter.ts"; import { officeRenderOptions } from "./tests/fixtures/office-render-options.ts"; window.stackedTools={renderSlide:(deck,slide,options)=>renderSlide(deck,slide,officeRenderOptions(options)),refreshTextLayout};',
        resolveDir: process.cwd(),
      },
      bundle: true,
      write: false,
      format: "iife",
      platform: "browser",
    });
    await page.addScriptTag({ content: bundle.outputFiles[0]!.text });
    const deck = createEmptyDeck();
    deck.theme.fonts.minor = { latin: "Aptos", eastAsian: "IPAGothic" };
    for (const height of [200, 90])
      deck.slides.push(
        createSlide(`s-${height}`, [
          createTextBox(
            `t-${height}`,
            createFrame(0, 0, 200 * 9525, height * 9525),
            createTextBody([createParagraph([createTextRun("甲乙丙丁AB", { size: 1800 })])], {
              vertical,
              insets: { left: 0, top: 0, right: 0, bottom: 0 },
            }),
          ),
        ]),
      );
    const result = await page.evaluate(async (deck) => {
      const tools = (
        window as unknown as { stackedTools: { renderSlide: typeof renderSlide; refreshTextLayout: typeof refreshTextLayout } }
      ).stackedTools;
      // PowerPoint COMで取得した文字枠: IPA 22.59504pt / Aptos 25.63504pt（18ptの本文）。
      const fontMetrics = (family: string) =>
        family === "IPAGothic"
          ? { ascent: 0.8798828125, descent: 0.19580078125, lineHeight: 1.07568359375 }
          : { ascent: 1.009765625, descent: 0.27490234375, lineHeight: 1.220703125 };
      const nodes = deck.slides.map((slide) => tools.renderSlide(deck, slide, { width: 1280, fontMetrics }).element);
      document.body.append(...nodes);
      await document.fonts.ready;
      const positions = (root: HTMLElement) => {
        const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT),
          range = document.createRange();
        const out: { text: string; x: number; y: number }[] = [];
        for (let node = walker.nextNode() as Text | null; node; node = walker.nextNode() as Text | null) {
          if (node.parentElement?.closest("[data-end]")) continue;
          for (let i = 0; i < node.length; i++) {
            range.setStart(node, i);
            range.setEnd(node, i + 1);
            const r = range.getBoundingClientRect();
            out.push({ text: node.data[i]!, x: r.x, y: r.y });
          }
        }
        return out;
      };
      return nodes.map((node) => {
        tools.refreshTextLayout(node, { fontMetrics });
        const before = positions(node);
        for (let i = 0; i < 3; i++) tools.refreshTextLayout(node);
        const after = positions(node);
        const columnWidth = () => Number.parseFloat(node.querySelector<HTMLElement>(".cx-p")!.style.lineHeight);
        const column = columnWidth();
        tools.refreshTextLayout(node, { fontMetrics: () => ({ ascent: 1, descent: 0.5, lineHeight: 1.5 }) });
        const changedColumn = columnWidth();
        tools.refreshTextLayout(node, { fontMetrics });
        return { before, after, column, changedColumn, restored: positions(node) };
      });
    }, deck);
    for (const item of result) {
      assert.deepEqual(item.before, item.after, "再計測で文字送りを二重に加えない");
      assert.ok(item.changedColumn > item.column, "フォント寸法の変更を列幅へ反映する");
      assert.deepEqual(item.before, item.restored, "フォント寸法を戻すと元の文字配置に戻る");
      assert.equal(item.before.map((p) => p.text).join(""), "甲乙丙丁AB");
      assert.ok(Math.abs(item.column - (25.63504 * 4) / 3) < 0.05, JSON.stringify(item));
    }
    const full = result[0]!.before,
      wrapped = result[1]!.before;
    assert.ok(Math.abs(full[1]!.y - full[0]!.y - (22.59504 * 4) / 3) < 0.05, JSON.stringify(full));
    assert.ok(Math.abs(full[5]!.y - full[4]!.y - (25.63504 * 4) / 3) < 0.05, JSON.stringify(full));
    assert.equal(wrapped[0]!.x, wrapped[1]!.x);
    assert.ok(vertical === "wordArtVert" ? wrapped[2]!.x > wrapped[0]!.x : wrapped[2]!.x < wrapped[0]!.x, JSON.stringify(wrapped));
    assert.ok(wrapped[2]!.y < wrapped[1]!.y, "3文字目は次の列の先頭へ折り返す");
  });

test("vertical-text-check", async ({ page }) => {
  const errors: string[] = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.goto(serverURL("playground"));
  await page.waitForFunction(() => !!window.playground);
  const bundle = await build({
    stdin: {
      contents:
        'import { measureTextBody } from "./packages/renderer/src/adapter.ts"; import { measureTableCellHeights, measureTextLayout } from "./packages/renderer/src/engine.ts"; import { inspectSlide } from "./packages/extension-office/src/model.ts"; window.verticalMeasure={measureTextBody,measureTableCellHeights,measureTextLayout,inspectSlide};',
      resolveDir: process.cwd(),
    },
    bundle: true,
    write: false,
    format: "iife",
    platform: "browser",
  });
  await page.addScriptTag({ content: bundle.outputFiles[0]!.text });
  const deck = createEmptyDeck();
  // Playwrightの依存に含まれる縦書き対応フォントを使う。游ゴシックがないCIでは、
  // 代替のWenQuanYi Zen Heiが日本語の縦方向の文字送りを0にしてしまう。
  deck.theme.fonts.minor.eastAsian = "IPAGothic";
  deck.slideSize = { cx: 1200 * 9525, cy: 700 * 9525 };
  const body = (vertical: (typeof TEXT_VERTICAL_MODES)[number]) =>
    createTextBody([createParagraph([createTextRun("甲乙丙丁AB", { size: 1800 })])], {
      vertical,
      insets: { left: 0, top: 0, right: 0, bottom: 0 },
    });
  deck.slides.push(
    createSlide(
      "s",
      TEXT_VERTICAL_MODES.map((mode, i) =>
        createTextBox(mode, createFrame((20 + i * 160) * 9525, 20 * 9525, 140 * 9525, 200 * 9525), body(mode)),
      ),
    ),
  );
  const wrapped = createTextBox("wrapped", createFrame(20 * 9525, 300 * 9525, 200 * 9525, 60 * 9525), body("eaVert"));
  const table = createTable("table", createFrame(400 * 9525, 300 * 9525, 100 * 9525, 160 * 9525), 1, 1);
  table.cells[0]!.text = body("eaVert");
  deck.slides[0]!.elements.push(wrapped, table);
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  await page.evaluate(() => document.fonts.ready);
  const state = () => page.evaluate(() => window.playground.canvas.editor.deck);
  const characters = (id: string) =>
    page.locator(`.pg-canvas .cx-slide [data-element-id="${id}"] .cx-text`).evaluate((text) => {
      const out: { char: string; x: number; y: number; width: number; height: number }[] = [];
      const walker = document.createTreeWalker(text, NodeFilter.SHOW_TEXT),
        range = document.createRange();
      for (let node = walker.nextNode() as Text | null; node; node = walker.nextNode() as Text | null) {
        if (node.parentElement?.closest("[data-end], [data-hang], .cx-bullet")) continue;
        for (let i = 0; i < node.length; i++) {
          range.setStart(node, i);
          range.setEnd(node, i + 1);
          const r = range.getBoundingClientRect();
          out.push({ char: node.data[i]!, x: r.x, y: r.y, width: r.width, height: r.height });
        }
      }
      return out;
    });
  for (const mode of TEXT_VERTICAL_MODES) {
    const chars = await characters(mode);
    assert.equal(chars.map((c) => c.char).join(""), "甲乙丙丁AB");
    const first = chars[0]!,
      second = chars[1]!;
    if (mode === "horz") assert.ok(second.x > first.x && Math.abs(second.y - first.y) < 1);
    else if (mode === "vert270") assert.ok(second.y < first.y && Math.abs(second.x - first.x) < 1);
    else assert.ok(second.y > first.y && Math.abs(second.x - first.x) < 1, `${mode}: ${JSON.stringify(chars)}`);
  }
  const wrapChars = await characters("wrapped");
  assert.ok(wrapChars[2]!.x < wrapChars[0]!.x, "日本語の縦書きは右の列から左の列へ折り返す");
  const measurements = await page.evaluate((deck) => {
    const tools = (
      window as unknown as {
        verticalMeasure: {
          measureTextBody: typeof measureTextBody;
          measureTableCellHeights: typeof measureTableCellHeights;
          measureTextLayout: typeof measureTextLayout;
          inspectSlide: typeof inspectSlide;
        };
      }
    ).verticalMeasure;
    const shape = deck.slides[0]!.elements.find((e) => e.id === "wrapped") as ShapeElement;
    const table = deck.slides[0]!.elements.find((e) => e.id === "table") as TableElement;
    return {
      extent: tools.measureTextBody(deck, shape.text!, shape.frame.cy),
      heights: tools.measureTableCellHeights(deck, table),
      lines: tools.measureTextLayout(document.querySelector<HTMLElement>(".pg-canvas .cx-slide")!).find((b) => b.elementId === "wrapped")!
        .paragraphs[0]!,
      issues: tools
        .inspectSlide(deck, "s", (body, inline) => tools.measureTextBody(deck, body, inline))
        .issues.filter((i) => i.elementId === "wrapped"),
    };
  }, deck);
  assert.ok(measurements.extent.height <= wrapped.frame.cy + 9525, JSON.stringify(measurements));
  assert.ok(measurements.extent.width > 24 * 9525 && measurements.extent.width < wrapped.frame.cx, JSON.stringify(measurements));
  assert.ok(measurements.heights[table.cells[0]!.id]! > 0);
  assert.equal(measurements.lines[0]!.text, "甲乙");
  assert.equal(measurements.lines.map((l) => l.text).join(""), "甲乙丙丁AB");
  assert.deepEqual(measurements.issues, []);
  for (const mode of TEXT_VERTICAL_MODES.filter((m) => m !== "horz")) {
    const beforeTyping = await state();
    await page.evaluate((id) => window.playground.canvas.startEditing(id), mode);
    await page.keyboard.press(mode === "vert270" ? "ArrowDown" : "ArrowUp");
    await page.keyboard.insertText("追記");
    const edited = (await state()).slides[0]!.elements.find((e) => e.id === mode) as ShapeElement;
    assert.equal(edited.text!.paragraphs[0]!.inlines.map((i) => (i.type === "text" ? i.text : "")).join(""), "甲乙丙丁A追記B");
    assert.equal(edited.text!.vertical, mode);
    await page.keyboard.press("Control+z");
    assert.deepEqual(await state(), beforeTyping);
    await page.keyboard.press("Escape");
  }
  await page.evaluate(() => window.playground.canvas.select(["horz"]));
  const before = await state();
  await setEditorProperty(page, "文字の方向", "eaVert");
  assert.equal(((await state()).slides[0]!.elements[0] as ShapeElement).text!.vertical, "eaVert");
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.deepEqual(await state(), before);
  await page.evaluate(async () => {
    const ui = window.playground;
    await ui.open(ui.save());
  });
  assert.deepEqual(await state(), before);
  const exported = await exportPptx(before),
    imported = importPptx(exported.data);
  // 検証用のIPAGothicは標準カタログにない。mainで追加したフォント診断も確認する。
  assert.deepEqual(
    exported.diagnostics.map(({ code, severity, path }) => ({ code, severity, path })),
    [{ code: "font-not-in-catalog", severity: "warning", path: ["theme", "fonts", "minor", "eastAsian"] }],
  );
  assert.deepEqual(imported.diagnostics, []);
  for (const [i, mode] of TEXT_VERTICAL_MODES.entries())
    assert.equal((imported.deck.slides[0]!.elements[i] as ShapeElement).text!.vertical, mode);
  mkdirSync("out", { recursive: true });
  writeFileSync("out/vertical-text.pptx", exported.data);
  await page.screenshot({ path: "out/vertical-text.png" });
  assert.deepEqual(errors, []);
});
