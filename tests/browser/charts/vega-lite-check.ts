import assert from "node:assert/strict";
import { mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { loadDocument } from "@ptica/document";
import { sampleVegaLiteSpec } from "@ptica/extension-vega-lite";
import { strFromU8, unzipSync } from "fflate";
import type { Page } from "playwright";
import { exportPptx } from "../../fixtures/office-sdk.ts";
import { chooseFromMenu, clickEditorButton, insertWithTool, pinSlideSidebar, revealProperty } from "../../playwright/editor-controls.ts";
import { measurementFonts, serverURL, test } from "../../playwright/fixtures.ts";

declare global {
  interface Window {
    basicSdk: typeof import("../../playwright/fixtures/portable-sdk.ts");
    staticImageCache: typeof import("../../playwright/fixtures/static-image-cache.ts");
  }
}

test.use({
  viewport: { width: 1800, height: 1400 },
  launchOptions: measurementFonts,
});

/** The PPTX that the playground exports, as a person downloads it. */
async function downloadPptx(page: Page): Promise<Uint8Array> {
  const download = page.waitForEvent("download");
  await page.evaluate(() => window.playground.downloadPptx());
  return readFileSync((await (await download).path())!);
}

/** The image of the picture that sits in the frame, from the slides of a PPTX. */
function pictureAt(pptx: Uint8Array, frame: { x: number; y: number; cx: number; cy: number }): Uint8Array {
  const parts = unzipSync(pptx);
  const xfrm = `<a:off x="${frame.x}" y="${frame.y}"/><a:ext cx="${frame.cx}" cy="${frame.cy}"/>`;
  for (const [name, data] of Object.entries(parts)) {
    const slide = /^ppt\/slides\/(slide\d+)\.xml$/.exec(name)?.[1];
    const picture = slide && (strFromU8(data).match(/<p:pic>[\s\S]*?<\/p:pic>/g) ?? []).find((xml) => xml.includes(xfrm));
    if (!picture) continue;
    const id = /r:embed="([^"]+)"/.exec(picture)![1];
    const relationship = strFromU8(parts[`ppt/slides/_rels/${slide}.xml.rels`]!)
      .match(/<Relationship [^>]*>/g)!
      .find((xml) => xml.includes(`Id="${id}"`))!;
    return parts[`ppt/${/Target="\.\.\/([^"]+)"/.exec(relationship)![1]}`]!;
  }
  throw new Error(`No picture sits in the frame: ${xfrm}`);
}

test("Officeを登録しないSDKで本文・表・Vegaを作り、編集可能な要素とPNGを同じPPTXへ出力する", async ({ page }) => {
  const { build } = await import("esbuild");
  const bundled = await build({
    entryPoints: ["tests/playwright/fixtures/portable-sdk.ts"],
    bundle: true,
    format: "iife",
    globalName: "basicSdk",
    metafile: true,
    write: false,
    platform: "browser",
  });
  const output = Object.values(bundled.metafile.outputs)[0]!;
  assert.ok(!Object.entries(output.inputs).some(([path, info]) => info.bytesInOutput > 0 && path.includes("packages/extension-office/")));
  await page.addScriptTag({ content: bundled.outputFiles[0]!.text });
  await page.evaluate(() => window.basicSdk.start());
  await page.keyboard.insertText("文");
  const bytes = await page.evaluate(() => window.basicSdk.finish());
  mkdirSync("out", { recursive: true });
  writeFileSync("out/vega-basic-sdk.pptx", Uint8Array.from(bytes));
  const parts = unzipSync(Uint8Array.from(bytes)),
    slide = strFromU8(parts["ppt/slides/slide1.xml"]!);
  assert.ok(slide.includes("<a:t>本文</a:t>") && slide.includes("<a:tbl>") && slide.includes("<p:pic>"));
  assert.ok(slide.includes('prst="triangle"') && slide.includes("<a:gradFill") && slide.includes('<a:alpha val="60000"'));
  assert.ok(Object.keys(parts).some((name) => name.startsWith("ppt/media/") && name.endsWith(".png")));
});

test("an export with chart images drawn ahead gives the images that drawing them again gives, after each kind of edit", async ({
  page,
}) => {
  const { build } = await import("esbuild");
  const bundled = await build({
    entryPoints: ["tests/playwright/fixtures/static-image-cache.ts"],
    bundle: true,
    format: "iife",
    globalName: "staticImageCache",
    write: false,
    platform: "browser",
  });
  await page.addScriptTag({ content: bundled.outputFiles[0]!.text });
  const report = await page.evaluate(() => window.staticImageCache.run());
  const changes: Record<string, string[]> = {
    data: ["a"],
    size: ["a"],
    "document theme": ["a"],
    "master theme": ["b"],
    "move to master": ["a"],
    "undo all": ["a", "b"],
  };
  for (const step of report) {
    assert.equal(step.cachedDraws, 0, `${step.name}: the export draws no chart that the cache drew`);
    for (const chart of step.charts) {
      assert.ok(chart.same, `${step.name}: chart ${chart.id} matches the image drawn again`);
      // Each edit changes the image of the charts it affects, so the comparison covers what the edit changed.
      if (step.name !== "start") assert.equal(chart.changed, changes[step.name]!.includes(chart.id), `${step.name}: chart ${chart.id}`);
    }
  }
});

test("vega-lite-check", async ({ context }) => {
  const url = serverURL("playground");

  const page = await context.newPage();
  const errors: string[] = [];
  page.on("pageerror", (error) => errors.push(error.message));
  await page.goto(url);
  await clickEditorButton(page, "スライドを追加");
  // A chart that a person inserts comes with data of its own.
  await insertWithTool(page, "そのほか", "Vega-Liteグラフ");
  await page.locator('.pg-canvas [data-vega-ready="true"]').waitFor();
  await clickEditorButton(page, "元に戻す");
  const edited = await page.evaluate((spec) => {
    const p = window.playground;
    const content = { type: "custom", extension: "ptica:vega-lite", id: "vega-test", x: 80, y: 80, width: 480, input: { spec } };
    const result = p.tools.execute("edit_deck", {
      baseVersion: p.canvas.editor.version,
      title: "LLMからグラフを追加",
      edits: [{ type: "addContent", slideId: p.canvas.state.slideId, content }],
    });
    p.canvas.select(["vega-test"]);
    return result;
  }, sampleVegaLiteSpec);
  assert.equal(edited.isError, false, edited.content);
  await page.locator('.pg-canvas [data-vega-ready="true"]').waitFor();
  const state = () =>
    page.evaluate(() => {
      const p = window.playground;
      return { element: p.canvas.editor.deck.slides[p.canvas.state.slideIndex]!.elements.at(-1)!, version: p.canvas.editor.version };
    });
  const initial = await state();
  await page.getByRole("tab", { name: "デザイン", exact: true }).click();
  assert.equal(await page.getByRole("button", { name: "今の表示を保つ", exact: true }).isDisabled(), true);
  assert.equal(await page.getByRole("button", { name: "保った表示に戻す", exact: true }).isDisabled(), true);
  assert.equal(await page.getByLabel("Vega-Lite仕様JSON", { exact: true }).isVisible(), false);
  // The path names the chart as its extension does.
  assert.equal(await page.locator('.pg-scope-bar [aria-current="page"]').textContent(), "Vega-Liteグラフ");
  assert.equal(initial.element.type, "custom");
  // 実際のマウス入力でリサイズと移動を確認する。
  const resize = page.locator('.pg-canvas [data-handle="shape:se"]');
  const box = (await resize.boundingBox())!;
  await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2);
  await page.mouse.down();
  await page.mouse.move(box.x + 80, box.y + 50, { steps: 5 });
  await page.mouse.up();
  assert.ok((await state()).element.frame.cx > initial.element.frame.cx);
  await page.evaluate(() => window.playground.canvas.undo());
  assert.deepEqual((await state()).element, initial.element);
  const chart = page.locator(`.pg-canvas .cx-element[data-element-id="${initial.element.id}"]`).first();
  const chartBox = (await chart.boundingBox())!;
  await page.mouse.move(chartBox.x + 25, chartBox.y + 25);
  await page.mouse.down();
  await page.mouse.move(chartBox.x + 70, chartBox.y + 55, { steps: 5 });
  await page.mouse.up();
  assert.notEqual((await state()).element.frame.x, initial.element.frame.x);
  await page.evaluate(() => window.playground.canvas.undo());
  await clickEditorButton(page, "グラフを操作");
  assert.equal(await page.getByRole("button", { name: "グラフを操作", exact: true }).count(), 0);
  assert.equal(await page.getByRole("button", { name: "グラフの操作を終える", exact: true }).getAttribute("aria-pressed"), "true");
  const range = page.locator('.pg-canvas input[type="range"]');
  await range.fill("30");
  await range.dispatchEvent("input");
  assert.equal((await state()).version, initial.version + 4);
  await page.getByRole("tab", { name: "デザイン", exact: true }).click();
  await clickEditorButton(page, "今の表示を保つ");
  await page.waitForFunction(() => {
    const p = window.playground;
    const element = p.canvas.editor.deck.slides[p.canvas.state.slideIndex]!.elements.at(-1)!;
    return element.type === "custom" && (element.data as { spec: { params: { value: number }[] } }).spec.params[0]!.value === 30;
  });
  const filterSaved = await state();
  await range.fill("10");
  await range.dispatchEvent("input");
  await clickEditorButton(page, "保った表示に戻す");
  await page.waitForFunction(() => document.querySelector<HTMLInputElement>('.pg-canvas input[type="range"]')?.value === "30");
  assert.deepEqual(await state(), filterSaved, "保存状態へ戻す操作は文書を変更しない");
  await range.press("Escape");
  assert.equal(await page.evaluate(() => window.playground.canvas.state.mode.kind), "select");
  const saved = await page.evaluate(() => Array.from(window.playground.save()));
  const loaded = loadDocument(new Uint8Array(saved));
  const slideIndex = loaded.deck.slides.findIndex((slide) => slide.elements.some((element) => element.id === initial.element.id));
  const elementIndex = loaded.deck.slides[slideIndex]!.elements.findIndex((element) => element.id === initial.element.id);
  const element = loaded.deck.slides[slideIndex]!.elements[elementIndex]!;
  assert.equal(element.type, "custom");
  if (element.type !== "custom") throw new Error("独自要素がありません");
  // Saving keeps the data of the chart and no image of it.
  assert.ok(!loaded.deck.assets.some((asset) => asset.id.startsWith("snapshot-")));
  // A host without Vega-Lite reports the chart that it cannot export.
  const withoutVegaLite = await exportPptx(loaded.deck, { resolveAsset: (asset) => loaded.images[asset.id]! });
  assert.deepEqual(
    withoutVegaLite.diagnostics.filter((d) => d.code === "custom-element-unsupported").map((d) => d.path),
    [["slides", slideIndex, "elements", elementIndex]],
  );
  mkdirSync("out", { recursive: true });
  writeFileSync("out/vega-lite.ptica", new Uint8Array(saved));
  const download = page.waitForEvent("download");
  await clickEditorButton(page, "PowerPoint（.pptx）");
  const uiPptx = readFileSync((await (await download).path())!);
  writeFileSync("out/vega-lite.pptx", uiPptx);
  const parts = unzipSync(uiPptx);
  assert.ok(Object.entries(parts).some(([name, data]) => /^ppt\/slides\/slide\d+.xml$/.test(name) && strFromU8(data).includes("<p:pic>")));
  const png = await page.evaluate(async () => Array.from(await window.playground.canvas.output.renderSlidePng()));
  writeFileSync("out/vega-lite-slide.png", new Uint8Array(png));
  const pdf = await page.evaluate(async () => Array.from(await window.playground.canvas.output.exportPdf(960)));
  assert.equal(Buffer.from(pdf.slice(0, 5)).toString(), "%PDF-");
  writeFileSync("out/vega-lite.pdf", new Uint8Array(pdf));
  await page.evaluate((id) => {
    const p = window.playground;
    p.canvas.executeCommand("vegaLite.update", {
      elementId: id,
      spec: {
        data: { values: Array.from({ length: 10 }, (_, i) => ({ x: i, y: i * i })) },
        mark: "point",
        params: [{ name: "brush", select: "interval" }],
        encoding: {
          x: { field: "x", type: "quantitative" },
          y: { field: "y", type: "quantitative" },
          color: { condition: { param: "brush", value: "steelblue" }, value: "gray" },
        },
      },
    });
    p.canvas.startCustomInteraction(id);
  }, initial.element.id);
  await page.locator('.pg-canvas [data-vega-ready="true"]').waitFor();
  const beforeBrush = await state();
  const brushBox = (await chart.boundingBox())!;
  await page.mouse.move(brushBox.x + 80, brushBox.y + 80);
  await page.mouse.down();
  await page.mouse.move(brushBox.x + 260, brushBox.y + 250, { steps: 5 });
  await page.mouse.up();
  assert.deepEqual(await state(), beforeBrush, "範囲選択は文書を変更しない");
  const brush = page.locator(".pg-canvas .brush_brush path");
  assert.ok(await brush.count(), "範囲選択の描画が存在する");
  assert.ok((await brush.first().getAttribute("d"))!.length > 10);
  const selectedBounds = (await brush.first().boundingBox())!;
  await clickEditorButton(page, "今の表示を保つ");
  await page.waitForFunction((version) => window.playground.canvas.editor.version > version, beforeBrush.version);
  const savedBrush = await state();
  assert.ok(
    savedBrush.element.type === "custom" && (savedBrush.element.data as { spec: { params: { value?: unknown }[] } }).spec.params[0]!.value,
  );
  await page.locator('.pg-canvas [data-vega-ready="true"]').waitFor();
  const restoredBounds = (await brush.first().boundingBox())!;
  assert.ok(Math.abs(selectedBounds.width - restoredBounds.width) < 1);
  assert.ok(Math.abs(selectedBounds.height - restoredBounds.height) < 1);
  await page.evaluate(() => window.playground.canvas.undo());
  assert.deepEqual((await state()).element, beforeBrush.element);
  await page.evaluate(() => window.playground.canvas.redo());
  assert.deepEqual((await state()).element, savedBrush.element);
  assert.ok((await downloadPptx(page)).length > 1000);
  await chart.dblclick({ position: { x: 150, y: 150 } });
  await clickEditorButton(page, "今の表示を保つ");
  await page.waitForFunction(() => {
    const p = window.playground;
    const element = p.canvas.editor.deck.slides[p.canvas.state.slideIndex]!.elements.at(-1)!;
    return element.type === "custom" && (element.data as { spec: { params: { value?: unknown }[] } }).spec.params[0]!.value === undefined;
  });
  await page.evaluate((id) => {
    const p = window.playground;
    p.canvas.executeCommand("vegaLite.update", {
      elementId: id,
      spec: {
        data: { values: Array.from({ length: 10 }, (_, i) => ({ x: i, y: i * i })) },
        mark: "point",
        params: [{ name: "zoom", select: "interval", bind: "scales" }],
        encoding: { x: { field: "x", type: "quantitative" }, y: { field: "y", type: "quantitative" } },
      },
    });
    p.canvas.startCustomInteraction(id);
  }, initial.element.id);
  await page.locator('.pg-canvas [data-vega-ready="true"]').waitFor();
  const zoomBox = (await chart.boundingBox())!;
  const beforeZoom = await state();
  await page.mouse.move(zoomBox.x + zoomBox.width / 2, zoomBox.y + zoomBox.height / 2);
  await page.mouse.wheel(0, -350);
  // Vega shows no state that marks the end of the wheel zoom, so the pan starts after a pause.
  await page.waitForTimeout(150);
  await page.mouse.down();
  await page.mouse.move(zoomBox.x + zoomBox.width / 2 + 35, zoomBox.y + zoomBox.height / 2 + 20, { steps: 5 });
  await page.mouse.up();
  assert.deepEqual(await state(), beforeZoom, "ズームとパンは保存するまで文書を変更しない");
  await clickEditorButton(page, "今の表示を保つ");
  await page.waitForFunction((version) => window.playground.canvas.editor.version > version, beforeZoom.version);
  const zoomSaved = await state();
  assert.equal(zoomSaved.element.type, "custom");
  const extent = (zoomSaved.element as unknown as { data: { spec: { params: { value: { x: number[]; y: number[] } }[] } } }).data.spec
    .params[0]!.value;
  assert.ok(extent.x[1]! - extent.x[0]! < 9 && extent.y[1]! - extent.y[0]! < 81, "表示範囲が初期状態より拡大されている");
  await page.screenshot({ path: "out/vega-lite-ui.png" });
  await clickEditorButton(page, "グラフの操作を終える");
  assert.equal(await page.getByRole("button", { name: "今の表示を保つ", exact: true }).isDisabled(), true);
  const specInput = page.getByLabel("Vega-Lite仕様JSON", { exact: true });
  assert.equal(await specInput.isVisible(), false);
  // The specification has a section of its own, closed at first.
  await revealProperty(specInput);
  const valid = await specInput.inputValue();
  await specInput.fill("{");
  await clickEditorButton(page, "仕様を適用");
  assert.equal(await specInput.getAttribute("aria-invalid"), "true");
  assert.deepEqual(await state(), zoomSaved, "不正なJSONは文書を変更しない");
  const revised = { ...JSON.parse(valid), title: "仕様編集の確認" };
  await specInput.fill(JSON.stringify(revised));
  await clickEditorButton(page, "仕様を適用");
  await page.waitForFunction(() => {
    const p = window.playground;
    const element = p.canvas.editor.deck.slides[p.canvas.state.slideIndex]!.elements.at(-1)!;
    return element.type === "custom" && (element.data as { spec: { title?: string } }).spec.title === "仕様編集の確認";
  });
  assert.equal(await specInput.isVisible(), true, "the section stays open after applying");
  // An arrow connects a chart and a shape as it does two shapes, and follows the chart.
  const shapeId = await page.evaluate(() => {
    const p = window.playground;
    p.canvas.insert({ kind: "shape", geometry: "rect" });
    return p.canvas.state.selection[0]!;
  });
  await page.evaluate((ids) => window.playground.canvas.select(ids), ["vega-test", shapeId]);
  await chooseFromMenu(page, "線でつなぐ", "直線");
  const connected = await page.evaluate(() => {
    const p = window.playground;
    const line = p.canvas.editor.deck.slides[p.canvas.state.slideIndex]!.elements.find((el) => el.type === "shape" && el.connections)!;
    const frame = line.frame;
    const chart = p.canvas.editor.deck.slides[p.canvas.state.slideIndex]!.elements.find((el) => el.id === "vega-test")!;
    p.canvas.execute(
      [{ type: "setElementProps", elementId: "vega-test", props: { frame: { ...chart.frame, y: chart.frame.y + 360000 } } }],
      "移動",
    );
    const moved = p.canvas.editor.deck.slides[p.canvas.state.slideIndex]!.elements.find((el) => el.id === line.id)!.frame;
    return { connections: line.type === "shape" ? line.connections : undefined, followed: moved.y !== frame.y || moved.cy !== frame.cy };
  });
  assert.deepEqual(connected.connections?.start, { elementId: "vega-test", side: "right" });
  assert.ok(connected.followed, "the line follows the chart");
  await checkComposite(page);
  assert.deepEqual(errors, []);
  console.log("Vega-Liteの描画・移動・リサイズ・フィルタ/選択/ズーム状態の保存・Undo・デザインパネル・PNG・PPTX: 合格");
});

/** 子グラフの寸法を調整していないhconcatが、編集画面と保存画像の両方で枠の中央に縦横比を保って収まる。 */
async function checkComposite(page: Page) {
  const heatmap = {
    data: { values: Array.from({ length: 30 }, (_, i) => ({ 時刻: `${i % 6}時`, 地点: `地点${Math.floor(i / 6)}`, 値: i })) },
    mark: { type: "rect", tooltip: true },
    encoding: {
      x: { field: "時刻", type: "ordinal" },
      y: { field: "地点", type: "ordinal" },
      color: { field: "値", type: "quantitative", title: "観測値" },
    },
    width: 336,
    height: 278,
  };
  // PowerPointでの確認にも使えるよう、専用のスライドの中央へ置く。
  await clickEditorButton(page, "スライドを追加");
  const id = await page.evaluate(
    (spec) => {
      const p = window.playground;
      p.canvas.insert({ kind: "custom", extension: "ptica:vega-lite", input: { spec }, name: "Vega-Liteグラフ" });
      const chart = p.canvas.editor.deck.slides[p.canvas.state.slideIndex]!.elements.find((el) => el.id === p.canvas.state.selection[0])!;
      // 再現条件の874×346pt。
      const cx = 874 * 12700,
        cy = 346 * 12700,
        size = p.canvas.editor.deck.slideSize;
      p.canvas.execute(
        [
          {
            type: "setElementProps",
            elementId: chart.id,
            props: { frame: { ...chart.frame, x: Math.round((size.cx - cx) / 2), y: Math.round((size.cy - cy) / 2), cx, cy } },
          },
        ],
        "大きさ",
      );
      p.canvas.select([chart.id]);
      p.canvas.startCustomInteraction(chart.id);
      return chart.id;
    },
    { hconcat: [heatmap, heatmap] },
  );
  const host = page.locator(`.pg-canvas .cx-element[data-element-id="${id}"] [data-vega-ready="true"]`);
  await host.waitFor();
  const frame = (await page.locator(`.pg-canvas .cx-element[data-element-id="${id}"]`).first().boundingBox())!;
  const svg = (await host.locator("svg").first().boundingBox())!;
  const margins = { left: svg.x - frame.x, right: frame.x + frame.width - svg.x - svg.width, top: svg.y - frame.y };
  const bottom = frame.y + frame.height - svg.y - svg.height;
  assert.ok(Math.min(margins.left, margins.right, margins.top, bottom) > -1, `複合図が枠からはみ出す: ${JSON.stringify(margins)}`);
  assert.ok(
    Math.abs(margins.left - margins.right) < 1 && Math.abs(margins.top - bottom) < 1,
    `中央に置かれない: ${JSON.stringify(margins)}`,
  );
  assert.ok(Math.min(margins.left + margins.right, margins.top + bottom) < 1, "余らない方向を枠いっぱいに合わせる");
  // 拡縮後もツールチップがポインター下のマークに対応する。
  const cell = (await host.locator(".mark-rect path").nth(7).boundingBox())!;
  await page.mouse.move(cell.x + cell.width / 2, cell.y + cell.height / 2);
  const tooltip = host.locator(":scope > div").nth(2);
  await page.waitForFunction((el) => el?.style.display === "block", await tooltip.elementHandle());
  assert.match((await tooltip.textContent())!, /値: 7/);
  await clickEditorButton(page, "グラフの操作を終える");
  // The exported image has the aspect ratio of the frame, with the chart (its opaque part) where the canvas places it.
  const element = await page.evaluate(
    (id) => window.playground.canvas.editor.deck.slides.flatMap((slide) => slide.elements).find((el) => el.id === id)!,
    id,
  );
  const pptx = await downloadPptx(page);
  writeFileSync("out/vega-lite-composite.pptx", pptx);
  // PPTX places the image in the frame, at the same position and size.
  const image = pictureAt(pptx, element.frame);
  const header = new DataView(image.buffer, image.byteOffset, image.byteLength);
  assert.ok(Math.abs(header.getUint32(16) / header.getUint32(20) - 874 / 346) < 0.01, "the image has the aspect ratio of the frame");
  const bounds = await page.evaluate(async (bytes) => {
    const bitmap = await createImageBitmap(new Blob([Uint8Array.from(bytes)], { type: "image/png" }));
    const canvas = new OffscreenCanvas(bitmap.width, bitmap.height);
    const g = canvas.getContext("2d")!;
    g.drawImage(bitmap, 0, 0);
    const { data } = g.getImageData(0, 0, bitmap.width, bitmap.height);
    let left = bitmap.width,
      right = -1,
      top = bitmap.height,
      bottom = -1;
    for (let y = 0; y < bitmap.height; y++)
      for (let x = 0; x < bitmap.width; x++)
        if (data[(y * bitmap.width + x) * 4 + 3]! > 0) {
          left = Math.min(left, x);
          right = Math.max(right, x);
          top = Math.min(top, y);
          bottom = Math.max(bottom, y);
        }
    return { width: bitmap.width, height: bitmap.height, left, right: bitmap.width - 1 - right, top, bottom: bitmap.height - 1 - bottom };
  }, Array.from(image));
  assert.ok(
    Math.abs(bounds.left - bounds.right) <= 2 && Math.abs(bounds.top - bounds.bottom) <= 2,
    `the exported image does not center the chart: ${JSON.stringify(bounds)}`,
  );
  // The chart takes the same share of the frame on the canvas and in the exported image.
  assert.ok(
    Math.abs(bounds.left / bounds.width - margins.left / frame.width) < 0.01,
    `the canvas and the exported image place the chart differently: ${JSON.stringify({ bounds, margins })}`,
  );
}

test("vega-lite-check: a composite chart sits in the slide thumbnail where it sits on the canvas", async ({ page }) => {
  await page.goto(serverURL("playground"));
  const bars = {
    data: {
      values: [
        { 地域: "東", 売上: 3 },
        { 地域: "西", 売上: 5 },
      ],
    },
    mark: "bar",
    encoding: { x: { field: "地域", type: "nominal" }, y: { field: "売上", type: "quantitative" } },
    width: 80,
    height: 200,
  };
  const id = await page.evaluate(
    (spec) => {
      const p = window.playground;
      p.canvas.insert({ kind: "custom", extension: "ptica:vega-lite", input: { spec }, name: "Vega-Liteグラフ" });
      const chart = p.canvas.editor.deck.slides[p.canvas.state.slideIndex]!.elements.find((el) => el.id === p.canvas.state.selection[0])!;
      // The frame of the deck where the shift was reported. It is wider than the chart, which leaves space at both sides.
      const frame = { ...chart.frame, x: 731520, y: 1587500, cx: 10728960, cy: 4953000 };
      p.canvas.execute([{ type: "setElementProps", elementId: chart.id, props: { frame } }], "size");
      return chart.id;
    },
    { hconcat: [bars, bars] },
  );
  await pinSlideSidebar(page);
  // Where the chart lies across the width of its element: 0 is the left edge and 1 the right edge.
  const span = async (container: string) => {
    const element = page.locator(`${container} .cx-element[data-element-id="${id}"]`).first();
    await element.locator('[data-vega-ready="true"]').waitFor();
    const frame = (await element.boundingBox())!;
    const chart = (await element.locator("svg").first().boundingBox())!;
    return [(chart.x - frame.x) / frame.width, (chart.x + chart.width - frame.x) / frame.width] as const;
  };
  const canvas = await span(".pg-canvas");
  assert.ok(canvas[0] > 0.05 && Math.abs(canvas[0] + canvas[1] - 1) < 0.01, `the canvas centers the chart: ${canvas}`);
  const thumbnail = await span('.pg-thumb[aria-current="true"]');
  assert.ok(
    Math.abs(thumbnail[0] - canvas[0]) < 0.01 && Math.abs(thumbnail[1] - canvas[1]) < 0.01,
    `the thumbnail places the chart as the canvas does: ${JSON.stringify({ canvas, thumbnail })}`,
  );
});
