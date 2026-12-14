import assert from "node:assert/strict";
import { readFileSync, writeFileSync } from "node:fs";
import { build } from "esbuild";
import {
  createEmptyDeck,
  createParagraph,
  createTextBody,
  createTextRun,
  type ShapeElement,
} from "../../../packages/extension-office/src/model.ts";
import type { measureTextBody } from "../../../packages/extension-office/src/renderer.ts";
import { clickEditorButton, panelField, revealProperty } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1800, height: 1200 } });

test("autofit-check", async ({ context }) => {
  const url = serverURL("playground");

  const page = await context.newPage();
  const errors: string[] = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.goto(url);
  await page.evaluate(() => document.fonts.ready);
  await clickEditorButton(page, "スライドを追加");
  await clickEditorButton(page, "テキストを挿入");
  const id = await page.evaluate(() => window.playground.canvas.state.selection[0]!);
  const element = () =>
    page.evaluate((id) => {
      const pg = window.playground;
      return pg.canvas.editor.deck.slides[pg.canvas.state.slideIndex]!.elements.find((e) => e.id === id) as ShapeElement;
    }, id);
  assert.equal((await element()).text!.autofit.kind, "resizeShape");
  assert.equal((await element()).text!.wrap, false);
  // 空の新規枠は1文字幅・1行高で作成する。
  const inserted = await element();
  await (await panelField(page, "表示倍率")).selectOption("fit");
  await page.locator(`.pg-canvas [data-element-id="${id}"] > .cx-text`).dblclick();
  await page.keyboard.insertText("短い本文");
  const small = await element();
  await page.keyboard.insertText("を入力すると、幅が自動的に広がります。");
  const wide = await element();
  assert.ok(wide.frame.cx > small.frame.cx);
  const cdp = await page.context().newCDPSession(page);
  await cdp.send("Input.imeSetComposition", { text: "にほんご", selectionStart: 4, selectionEnd: 4 });
  await cdp.send("Input.insertText", { text: "日本語" });
  assert.ok((await element()).frame.cx > wide.frame.cx);
  await page.keyboard.press("Enter");
  await page.keyboard.insertText("2行目");
  const tall = await element();
  assert.ok(tall.frame.cy > wide.frame.cy);
  await page.keyboard.press("Control+z");
  // 続けた入力（改行とIME確定を含む）は1回のUndoで戻り、空の枠は挿入時の寸法に戻る。
  const undo = await element();
  assert.deepEqual(undo, inserted);
  await page.keyboard.press("Control+Shift+z");
  assert.deepEqual(await element(), tall);
  await page.keyboard.press("Escape");
  const property = async (label: string, value: string) => {
    await page.evaluate(() => new Promise<void>((resolve) => requestAnimationFrame(() => resolve())));
    const field = await panelField(page, label);
    await field.fill(value);
    await field.press("Tab");
    await page.evaluate(() => new Promise<void>((resolve) => requestAnimationFrame(() => resolve())));
  };
  await property("文字サイズ(pt)", "28");
  assert.equal((await element()).text!.paragraphs[0]!.endStyle.size, 2800);
  assert.ok((await element()).frame.cy >= wide.frame.cy);
  assert.equal(await page.getByRole("button", { name: "文字書式を適用", exact: true }).count(), 0);
  await (await panelField(page, "図形内でテキストを折り返す")).check();
  await property("横幅(cm)", "4");
  const wrapped = await element();
  assert.equal(wrapped.frame.cx, 1440000);
  assert.ok(wrapped.frame.cy > wide.frame.cy);
  await (await panelField(page, "テキストの自動調整")).selectOption("shrinkText");
  // 長文は縮小され、後で入力する28ptの短文は原寸で収まる枠にする。
  // 1.5cmは代替フォントの行高と境界が重なり、短文にも正しく縮小が必要になることがある。
  await property("高さ(cm)", "2");
  const shrunk = await element();
  assert.equal(shrunk.text!.autofit.kind, "shrinkText");
  assert.ok(shrunk.text!.autofit.kind === "shrinkText" && shrunk.text!.autofit.fontScale! < 100000, JSON.stringify(shrunk));
  assert.equal(shrunk.text!.paragraphs[0]!.endStyle.size, 2800);
  const report = await page.evaluate(async () => {
    const pg = window.playground;
    return pg.canvas.output.inspectSlide();
  });
  assert.equal(report.issues.filter((i) => i.code === "text-overflow").length, 0, JSON.stringify(report));
  const download = page.waitForEvent("download");
  await clickEditorButton(page, "PPTX をダウンロード");
  writeFileSync("out/autofit.pptx", readFileSync((await (await download).path())!));
  await page.evaluate((id) => {
    const pg = window.playground;
    pg.canvas.startEditing(id);
    pg.canvas.text.setSelection(0, 10000);
  }, id);
  await page.keyboard.insertText("短文");
  await page.keyboard.press("Escape");
  assert.deepEqual((await element()).text!.autofit, { kind: "shrinkText", fontScale: 100000 });
  const before = await element();
  await page.evaluate(async () => {
    const pg = window.playground;
    await pg.open(pg.save());
  });
  const saved = await page.evaluate((id) => {
    const pg = window.playground;
    return pg.canvas.editor.deck.slides.flatMap((s) => s.elements).find((e) => e.id === id);
  }, id);
  assert.deepEqual(saved, before);
  assert.deepEqual(errors, []);
  await page.screenshot({ path: "out/autofit.png" });
  const bytes = await page.evaluate(async () => Array.from(await window.playground.canvas.output.renderSlidePng()));
  writeFileSync("out/autofit-slide.png", new Uint8Array(bytes));
  await page.evaluate((id) => {
    const ui = window.playground;
    ui.canvas.selectSlide(ui.canvas.editor.deck.slides.findIndex((slide) => slide.elements.some((element) => element.id === id)));
    ui.canvas.select([id]);
    (document.querySelector(".ptica-editor") as HTMLElement).style.setProperty("--pg-right", "240px");
    for (const [key, value] of Object.entries({
      "editor-background": "#22272e",
      "sideBar-background": "#252526",
      "input-background": "#313134",
      foreground: "#eeeeee",
      descriptionForeground: "#b5b5bd",
    }))
      document.body.style.setProperty(`--vscode-${key}`, value);
  }, id);
  const modes = page.getByLabel("テキストの自動調整", { exact: true });
  for (const mode of ["none", "resizeShape", "shrinkText"]) {
    await (await revealProperty(modes)).selectOption(mode);
    await page.evaluate(() => new Promise<void>((resolve) => requestAnimationFrame(() => requestAnimationFrame(() => resolve()))));
    const layout = await modes.evaluate((node) => {
      const select = node as HTMLSelectElement;
      const section = select.closest("section")!;
      const style = getComputedStyle(select);
      const canvas = document.createElement("canvas");
      const ctx = canvas.getContext("2d")!;
      ctx.font = style.font;
      const check = section.querySelector('input[type="checkbox"]')!;
      return {
        font: style.font,
        width: select.clientWidth,
        textWidth: ctx.measureText(select.selectedOptions[0]!.text).width,
        fits: ctx.measureText(select.selectedOptions[0]!.text).width + 32 < select.clientWidth,
        overflow: section.scrollWidth > section.clientWidth,
        // 選択肢の補足は画面に出さず、ツールチップと読み上げにだけ持たせる。
        rows: check.getBoundingClientRect().top >= select.getBoundingClientRect().bottom,
        described: !!select.title && select.getAttribute("aria-description") === select.title && !section.querySelector(".pg-field-help"),
      };
    });
    assert.ok(
      layout.fits && !layout.overflow && layout.rows && layout.described,
      `240pxのパネルで${mode}を省略せずに表示する: ${JSON.stringify(layout)}`,
    );
  }
  await page.locator(".pg-autofit-fields").screenshot({ path: "out/autofit-controls.png" });
  console.log("自動調整: 入力に伴う幅・高さ、書式の自動適用、折り返し、縮小と復元、保存再読込が合格");
});

test("行末の折り返し空白を本文のはみ出しに数えず、折り返さない空白幅は保つ", async ({ page }) => {
  const bundle = await build({
    stdin: {
      contents: 'import {measureTextBody} from "./packages/extension-office/src/renderer.ts"; window.autofitMeasure={measureTextBody};',
      resolveDir: process.cwd(),
    },
    bundle: true,
    write: false,
    format: "iife",
    platform: "browser",
  });
  await page.setContent("<!doctype html><body></body>");
  await page.addScriptTag({ content: bundle.outputFiles[0]!.text });
  const deck = createEmptyDeck();
  deck.theme.fonts = { major: { latin: "monospace", eastAsian: "monospace" }, minor: { latin: "monospace", eastAsian: "monospace" } };
  const body = createTextBody([createParagraph([createTextRun("AAAA AAAA AAAA", { size: 1800 })])], {
    insets: { left: 0, right: 0, top: 0, bottom: 0 },
  });
  const result = await page.evaluate(
    ({ deck, body }) => {
      const measure = (window as unknown as { autofitMeasure: { measureTextBody: typeof measureTextBody } }).autofitMeasure.measureTextBody;
      const canvas = document.createElement("canvas"),
        ctx = canvas.getContext("2d")!;
      ctx.font = "24px monospace";
      // 二語は収まり、次の空白だけが行末へぶら下がる幅。フォントの固定字幅に依存しない。
      const width = Math.ceil((ctx.measureText("AAAA AAAA").width + ctx.measureText(" ").width / 2) * 9525);
      const wrapped = measure(deck, body, width);
      const unwrapped = measure(deck, { ...body, wrap: false }, width);
      const tail = {
        ...body,
        wrap: false,
        paragraphs: body.paragraphs.map((p) => ({
          ...p,
          inlines: p.inlines.map((i) => (i.type === "text" ? { ...i, text: `${i.text}   ` } : i)),
        })),
      };
      return { width, wrapped, unwrapped, tail: measure(deck, tail, width) };
    },
    { deck, body },
  );
  assert.ok(result.wrapped.width <= result.width, JSON.stringify(result));
  assert.ok(result.wrapped.height > result.unwrapped.height, "本文は二行へ折り返す");
  assert.ok(result.unwrapped.width > result.width, "折り返さない本文の幅は過小評価しない");
  assert.ok(result.tail.width > result.unwrapped.width, "折り返さない末尾空白は幅に含める");
});
