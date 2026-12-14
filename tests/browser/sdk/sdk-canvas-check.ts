import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { build } from "esbuild";
import { strFromU8, unzipSync } from "fflate";
import type { SlideCanvas } from "../../../packages/canvas/src/index.ts";

declare global {
  interface Window {
    canvasExample: SlideCanvas;
    exportCanvasPptx(): Promise<number[]>;
  }
}

import { test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1000, height: 700 } });

test("sdk-canvas-check", async ({ context }) => {
  const page = await context.newPage();
  const errors: string[] = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.route("http://localhost/canvas-example", (route) =>
    route.fulfill({ contentType: "text/html", body: "<!doctype html><html><body></body></html>" }),
  );
  await page.goto("http://localhost/canvas-example");
  await page.setContent(
    '<!doctype html><div id="toolbar"><button id="bold">太字</button><button id="undo">元に戻す</button></div><div id="canvas" style="height:600px"></div>',
  );
  await page.addStyleTag({ content: readFileSync("packages/canvas/canvas.css", "utf8") });
  const result = await build({
    entryPoints: ["tests/playwright/fixtures/basic-canvas.ts"],
    metafile: true,
    bundle: true,
    format: "iife",
    write: false,
  });
  const forbidden = Object.keys(result.metafile.inputs).filter((path) =>
    /(?:^|\/)packages\/(?:extension-office|extension-smartart|editor-ui)\//.test(path),
  );
  assert.deepEqual(forbidden, []);
  await page.addScriptTag({ content: result.outputFiles[0]!.text });
  assert.equal(await page.locator("#canvas header,#canvas footer,#canvas .pg-inspector,#canvas .pg-slides").count(), 0);
  await page.evaluate(() => {
    const c = window.canvasExample;
    c.select(["t"]);
    c.startEditing("t");
    c.text.setSelection(0, 2);
  });
  await page.locator("#bold").click();
  const styles = await page.evaluate(() => {
    const el = window.canvasExample.editor.deck.slides[0]!.elements[0]!;
    if (el.type !== "shape") throw new Error("文字要素がありません");
    return el.text!.paragraphs[0]!.inlines.map((run) => ({ bold: run.style.bold, text: run.type === "text" ? run.text : "" }));
  });
  assert.equal(styles[0]!.text, "外部");
  assert.equal(styles[0]!.bold, true);
  assert.equal(styles[1]!.bold, false);
  await page.locator("#undo").click();
  await page.evaluate(() => window.canvasExample.exitMode("text"));
  const rect = page.locator('.pg-canvas .cx-element[data-element-id="rectangle"]');
  const frame = () => page.evaluate(() => window.canvasExample.editor.deck.slides[0]!.elements.find((el) => el.id === "rectangle")!.frame);
  const drag = async (target: typeof rect, dx: number, dy: number) => {
    const bounds = await target.boundingBox();
    assert.ok(bounds);
    const x = bounds.x + bounds.width / 2,
      y = bounds.y + bounds.height / 2;
    await page.mouse.move(x, y);
    await page.mouse.down();
    await page.mouse.move(x + dx, y + dy, { steps: 8 });
    await page.mouse.up();
  };
  const initial = await frame();
  await rect.click();
  assert.deepEqual(await page.evaluate(() => window.canvasExample.state.selection), ["rectangle"]);
  await drag(rect, 48, 30);
  const moved = await frame();
  assert.ok(moved.x > initial.x && moved.y > initial.y);
  assert.equal(moved.cx, initial.cx);
  assert.equal(moved.cy, initial.cy);
  await drag(page.locator('[data-handle="shape:se"]'), 30, 20);
  const resized = await frame();
  assert.ok(resized.cx > moved.cx && resized.cy > moved.cy);
  await page.locator("#undo").click();
  assert.deepEqual(await frame(), moved);
  await page.evaluate(() => window.canvasExample.redo());
  assert.deepEqual(await frame(), resized);
  await page.evaluate(() => window.canvasExample.tables.insert(3, 3));
  const cells = page.locator(".cx-cell");
  assert.equal(await cells.count(), 9);
  await cells.first().dblclick();
  await page.keyboard.insertText("編集したセル");
  await page.keyboard.press("Escape");
  assert.match((await cells.first().textContent()) ?? "", /編集したセル/);
  await page.locator("#undo").click();
  assert.doesNotMatch((await cells.first().textContent()) ?? "", /編集したセル/);
  await page.evaluate(() => window.canvasExample.redo());
  const pptx = unzipSync(Uint8Array.from(await page.evaluate(() => window.exportCanvasPptx())));
  const xml = strFromU8(pptx["ppt/slides/slide1.xml"]!);
  const shapes = xml.match(/<p:sp>.*?<\/p:sp>/gs) ?? [];
  assert.ok(shapes.some((shape) => shape.includes("外部") && shape.includes("ツールバー")));
  assert.ok(
    shapes.some(
      (shape) =>
        shape.includes('prst="rect"') &&
        shape.includes(`<a:off x="${resized.x}" y="${resized.y}"`) &&
        shape.includes(`<a:ext cx="${resized.cx}" cy="${resized.cy}"`),
    ),
  );
  assert.match(xml, /<a:tbl>.*?<a:tc>.*?編集したセル.*?<\/a:tc>.*?<\/a:tbl>/s);
  await page.evaluate(() => window.canvasExample.dispose());
  assert.equal(await page.locator(".pg-canvas").count(), 0);
  assert.deepEqual(errors, []);
  console.log("Canvas単独の選択・移動・サイズ変更・表編集・UndoとネイティブPPTXを確認");
});

test("sdk-canvas-check: 独立した本文拡張と入力プラグイン", async ({ context }) => {
  const page = await context.newPage();
  await page.route("http://localhost/text-card-example", (route) =>
    route.fulfill({ contentType: "text/html", body: '<div id="canvas" style="height:600px"></div>' }),
  );
  await page.goto("http://localhost/text-card-example");
  await page.addStyleTag({ content: readFileSync("packages/canvas/canvas.css", "utf8") });
  const result = await build({
    stdin: {
      resolveDir: process.cwd(),
      contents: `
    import { createEmptyDeck, createSlide, Editor } from '@ptica/core';
    import { SlideCanvas } from '@ptica/canvas';
    import { createTextCardExtensions } from './packages/example-text-card/src/index.ts';
    import { createTextCardRenderers } from './packages/example-text-card/src/renderer.ts';
    import { textCardPlugin } from './packages/example-text-card/src/ui.ts';
    const deck = createEmptyDeck(); deck.slides.push(createSlide('s'));
    window.canvasExample = new SlideCanvas(document.getElementById('canvas'), {editor: new Editor(deck, {extensions: createTextCardExtensions()}), customRenderers: createTextCardRenderers(), plugins: [textCardPlugin]});
  `,
    },
    bundle: true,
    format: "iife",
    write: false,
  });
  await page.addScriptTag({ content: result.outputFiles[0]!.text });
  await page.locator(".pg-canvas").focus();
  await page.keyboard.press("Alt+Shift+KeyT");
  const textValue = (slot: string) =>
    page.evaluate((name) => {
      const element = window.canvasExample.editor.deck.slides[0]!.elements[0]!;
      if (element.type !== "custom") throw new Error("Text card not found.");
      return element.textSlots![name]!.paragraphs.map((p) => p.inlines.map((r) => (r.type === "text" ? r.text : "\n")).join("")).join("\n");
    }, slot);
  const title = page.locator('[data-text-slot="title"]');
  await title.dblclick();
  await page.keyboard.press("Control+a");
  await page.keyboard.insertText("ブラウザの見出し");
  assert.equal(await textValue("title"), "ブラウザの見出し");
  await page.keyboard.press("Escape");
  const body = page.locator('[data-text-slot="body"]');
  await body.dblclick();
  await page.keyboard.press("Control+a");
  await page.keyboard.insertText("本文を編集");
  assert.equal(await textValue("body"), "本文を編集");
  await page.evaluate(() => window.canvasExample.undo());
  assert.equal(await textValue("body"), "本文");
  assert.equal(await textValue("title"), "ブラウザの見出し");
  const cdp = await context.newCDPSession(page);
  await page.keyboard.press("Control+a");
  await cdp.send("Input.imeSetComposition", { text: "へんかん", selectionStart: 4, selectionEnd: 4 });
  assert.equal(await textValue("body"), "本文");
  await cdp.send("Input.insertText", { text: "変換" });
  await page.waitForFunction(() => !window.canvasExample.state.busy);
  assert.equal(await textValue("body"), "変換");
  assert.equal(await textValue("title"), "ブラウザの見出し");
  await page.evaluate(() => window.canvasExample.undo());
  assert.equal(await textValue("body"), "本文");
  await page.evaluate(() => window.canvasExample.dispose());
  assert.equal(await page.locator("[data-canvas-plugin]").count(), 0);
});

test("sdk-canvas-check: Officeの星形のドラッグ中・確定後・Undoで同じ輪郭を使う", async ({ page }) => {
  await page.route("http://localhost/star", (route) =>
    route.fulfill({ contentType: "text/html", body: '<!doctype html><div id="canvas" style="height:600px"></div>' }),
  );
  await page.goto("http://localhost/star");
  await page.addStyleTag({ content: readFileSync("packages/canvas/canvas.css", "utf8") });
  const bundle = await build({ entryPoints: ["tests/playwright/fixtures/office-canvas.ts"], bundle: true, write: false });
  await page.addScriptTag({ content: bundle.outputFiles[0]!.text });
  const path = page.locator('.pg-canvas .cx-element[data-element-id="star"] path').first();
  const initial = await path.getAttribute("d");
  const version = () => page.evaluate(() => window.canvasExample.editor.version);
  const before = await version();
  const handle = await page.locator('[data-handle="adjust:0"]').boundingBox();
  assert.ok(handle);
  const x = handle.x + handle.width / 2,
    y = handle.y + handle.height / 2;
  await page.mouse.move(x, y);
  await page.mouse.down();
  await page.mouse.move(x, y + 20, { steps: 5 });
  const preview = await path.getAttribute("d");
  assert.notEqual(preview, initial);
  assert.equal(await version(), before);
  await page.mouse.up();
  assert.equal(await path.getAttribute("d"), preview);
  assert.equal(await version(), before + 1);
  const xml = strFromU8(unzipSync(Uint8Array.from(await page.evaluate(() => window.exportCanvasPptx())))["ppt/slides/slide1.xml"]!);
  assert.match(xml, /prst="star5"/);
  assert.doesNotMatch(xml, /fmla="val 19098"/);
  await page.evaluate(() => window.canvasExample.undo());
  assert.equal(await path.getAttribute("d"), initial);
  await page.evaluate(() => window.canvasExample.dispose());
});
