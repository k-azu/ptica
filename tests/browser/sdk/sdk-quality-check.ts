import assert from "node:assert/strict";
import { mkdirSync } from "node:fs";
import { build } from "esbuild";
import { PNG } from "pngjs";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1440, height: 1000 } });

test("sdk-quality-check", async ({ context }) => {
  const url = serverURL("playground");

  const page = await context.newPage();
  await page.goto(url);
  await page.locator(".pg-canvas .cx-slide").waitFor();
  const result = await build({
    stdin: {
      contents: `
    import { createDeck, createSlide, createLine } from './packages/extension-office/src/model.ts';
    import { renderSlide } from './packages/renderer/src/adapter.ts';
    import { officeRenderOptions } from './tests/fixtures/office-render-options.ts';
    const deck = createDeck();
    const line = createLine('same', {x:952500,y:952500}, {x:1905000,y:952500}, {arrow:true});
    deck.slides.push(createSlide('s', [line]));
    const host = document.createElement('div');
    host.id='marker-test'; Object.assign(host.style, {position:'fixed',left:'0',top:'0',zIndex:'999999',background:'white'});
    document.body.append(host);
    for (const color of ['FF0000', '0000FF']) {
      line.line.color={kind:'rgb',value:color};
      host.append(renderSlide(deck, deck.slides[0], officeRenderOptions({width:320})).element);
    }
  `,
      resolveDir: process.cwd(),
    },
    bundle: true,
    format: "iife",
    write: false,
  });
  await page.addScriptTag({ content: result.outputFiles[0]!.text });
  const blue = page.locator("#marker-test > :nth-child(2)");
  const together = PNG.sync.read(await blue.screenshot());
  await page.locator("#marker-test > :first-child").evaluate((el) => el.remove());
  const alone = PNG.sync.read(await page.locator("#marker-test > :first-child").screenshot());
  assert.deepEqual(together.data, alone.data, "別ビューの除去で矢印の色が変わらない");
  await page.locator("#marker-test").evaluate((el) => el.remove());
  const state = await page.evaluate(() => {
    const ui = window.playground;
    ui.canvas.editor.transact({
      operations: [{ type: "setSlideProps", slideId: ui.canvas.editor.deck.slides[0]!.id, props: { notes: "外部キー分離" } }],
    });
    const button = document.createElement("button");
    button.id = "outside-editor";
    button.textContent = "利用側のボタン";
    document.body.append(button);
    button.focus();
    return ui.canvas.editor.version;
  });
  await page.keyboard.press("Control+z");
  assert.equal(await page.evaluate(() => window.playground.canvas.editor.version), state);
  mkdirSync("out/sdk-quality", { recursive: true });
  await page.screenshot({ path: "out/sdk-quality/focus.png" });
  console.log("SDK品質: SVGマーカーの画素一致、外部UIのUndo分離が合格");
});
