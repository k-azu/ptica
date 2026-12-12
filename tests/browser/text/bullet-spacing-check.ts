import assert from "node:assert/strict";
import { mkdirSync, writeFileSync } from "node:fs";
import { bulletNumbers } from "../../../packages/core/src/index.ts";
import { getTextBody } from "../../../packages/extension-office/src/app-api.ts";
import { loadDocument, saveDocument } from "../../../packages/extension-office/src/document.ts";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  points,
} from "../../../packages/extension-office/src/model.ts";
import { exportPptx, importPptx } from "../../../packages/extension-office/src/pptx.ts";
import { panelField, revealProperty } from "../../playwright/editor-controls.ts";
import { measurementFonts, serverURL, test } from "../../playwright/fixtures.ts";

test.use({
  viewport: { width: 1440, height: 1000 },
  launchOptions: measurementFonts,
});

test("bullet-spacing-check", async ({ context }) => {
  const deck = createEmptyDeck();
  deck.theme.fonts.minor = { latin: "Arial", eastAsian: "メイリオ" };
  const blank = (id: string, y: number) =>
    createTextBox(id, createFrame(points(30), points(y), points(600), points(60)), createTextBody([]));
  deck.slides.push(
    createSlide("s", [
      blank("auto", 20),
      blank("panel", 100),
      // PowerPointの直接PNGでは、Arial 24ptの本文幅301ptに1行で収まる。
      createTextBox(
        "kerning",
        createFrame(points(30), points(400), points(325), points(80)),
        createTextBody(
          [
            createParagraph([createTextRun("AVATAR AVATAR AVATAR X", { size: 2400 })], {
              bullet: { kind: "char", char: "•", size: 100000 },
              marginLeft: points(24),
              indent: -points(18),
            }),
          ],
          { insets: { left: 0, right: 0, top: 0, bottom: 0 } },
        ),
      ),
      createTextBox(
        "number",
        createFrame(points(30), points(180), points(600), points(200)),
        createTextBody(
          [12345, 12346].map((n, index) =>
            createParagraph([createTextRun(`Body ${n}`, { size: 2000 })], {
              bullet: { kind: "number", scheme: "arabicPeriod", startAt: 12345, restart: index === 0 },
              marginLeft: points(24),
              indent: -points(18),
            }),
          ),
        ),
      ),
    ]),
  );
  const url = serverURL("playground");

  const page = await context.newPage();
  page.setDefaultTimeout(10000);
  const errors: string[] = [];
  page.on("pageerror", (error) => errors.push(error.message));
  await page.goto(url);
  await page.evaluate((deck) => {
    const pg = window.playground;
    pg.replaceDocument(deck, {});
    pg.canvas.startEditing("auto");
  }, deck);
  await page.evaluate(() => document.fonts.ready);
  const kerningLineCount = await page.locator('.pg-canvas [data-element-id="kerning"] .cx-text').evaluate((root) => {
    const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
    const tops = new Set<number>();
    while (walker.nextNode()) {
      const node = walker.currentNode;
      if (node.parentElement?.closest(".cx-bullet,[data-end]")) continue;
      const range = document.createRange();
      range.selectNodeContents(node);
      for (const rect of range.getClientRects()) if (rect.width) tops.add(rect.top);
    }
    return tops.size;
  });
  assert.equal(kerningLineCount, 1, "単語境界のカーニングを保ち、PowerPointと同じ1行に収める");
  const state = () => page.evaluate(() => window.playground.canvas.editor.deck);
  const select = (id: string) =>
    page.evaluate((id) => {
      const pg = window.playground;
      pg.canvas.stopEditing();
      pg.canvas.select([id]);
    }, id);
  const settle = () =>
    page.evaluate(() => new Promise<void>((resolve) => requestAnimationFrame(() => requestAnimationFrame(() => resolve()))));
  await page.keyboard.type("- ");
  const auto = getTextBody(await state(), "auto").paragraphs[0]!;
  assert.equal(auto.marginLeft, points(22.5));
  assert.equal(auto.indent, -points(22.5));
  await page.keyboard.type("Automatic bullet");
  await select("panel");
  await page.locator(".pg-properties").getByRole("radio", { name: "記号の箇条書き", exact: true }).click();
  await settle();
  const panel = getTextBody(await state(), "panel").paragraphs[0]!;
  assert.deepEqual([panel.marginLeft, panel.indent, panel.bullet], [auto.marginLeft, auto.indent, auto.bullet]);
  await (await panelField(page, "記号の候補")).selectOption("●");
  await settle();
  const beforeSize = await state();
  await (await revealProperty(page.getByLabel("記号・番号のサイズ", { exact: true }))).fill("200");
  await (await panelField(page, "記号・番号のサイズ")).press("Enter");
  await settle();
  assert.deepEqual(getTextBody(await state(), "panel").paragraphs[0]!.bullet, {
    kind: "char",
    char: "l",
    font: { kind: "name", value: "Wingdings" },
    size: 200000,
  });
  const afterSize = await state();
  const enlarged = getTextBody(afterSize, "panel").paragraphs[0]!;
  assert.equal(enlarged.marginLeft, points(22.5), "記号を大きくしても段落の本文位置を保持する");
  assert.equal(enlarged.marginLeft + enlarged.indent, 0, "記号位置を保持");
  await page.evaluate(() => window.playground.canvas.editor.undo());
  await settle();
  assert.deepEqual(await state(), beforeSize, "記号サイズの変更を一度でUndo");
  await page.evaluate(() => window.playground.canvas.editor.redo());
  await settle();
  assert.deepEqual(await state(), afterSize);
  assert.equal(await (await panelField(page, "記号の候補")).inputValue(), "●");
  const markers = page.locator('.pg-canvas [data-element-id="panel"] .cx-bullet');
  assert.ok((await markers.count()) > 0, "表示する記号がある");
  assert.equal(await markers.locator("svg,img").count(), 0, "黒丸も画像に置き換えずフォントで描く");
  assert.ok(
    await markers.evaluateAll((nodes) =>
      nodes.every((node) => node.textContent === "l" && (node as HTMLElement).style.fontFamily.includes("Wingdings")),
    ),
    "表示と編集中の記号を、指定されたWingdingsの文字で描く",
  );
  await page.evaluate(() => {
    const pg = window.playground;
    pg.canvas.startEditing("panel");
  });
  await page.keyboard.type("Large circle AVATAR e\u0301 👩‍💻");
  await select("panel");
  const adjust = page.getByRole("button", { name: "記号に合わせて本文位置を広げる", exact: true });
  assert.equal(await adjust.count(), 0, "書式変更で独自の間隔調整を要求しない");
  const placement = (id: string) =>
    page.locator(`.pg-canvas [data-element-id="${id}"] .cx-p`).evaluateAll((paragraphs) =>
      paragraphs.map((p) => {
        const marker = p.querySelector(".cx-bullet")!.getBoundingClientRect();
        const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
        let node = walker.nextNode();
        while (node?.parentElement?.closest(".cx-bullet,[data-end]")) node = walker.nextNode();
        if (!node) throw new Error("本文がありません");
        const range = document.createRange();
        range.setStart(node, 0);
        range.setEnd(node, 1);
        return {
          markerEnd: marker.right,
          body: range.getBoundingClientRect().left,
          margin: p.getBoundingClientRect().left + parseFloat(getComputedStyle(p).paddingLeft),
        };
      }),
    );
  const naturalPlacement = async (id: string) => {
    for (const p of await placement(id))
      assert.ok(Math.abs(p.body - Math.max(p.markerEnd, p.margin)) < 0.1, "本文は指定位置か、幅を超えた記号の直後から始まる");
  };
  await naturalPlacement("panel");
  const beforeFont = await state();
  await (await panelField(page, "文字サイズ(pt)")).fill("36");
  await (await panelField(page, "文字サイズ(pt)")).press("Enter");
  await settle();
  const afterFont = await state();
  const grown = getTextBody(afterFont, "panel").paragraphs[0]!;
  assert.equal(grown.marginLeft, enlarged.marginLeft, "本文サイズを変えても段落の本文位置を保持する");
  assert.equal(grown.marginLeft + grown.indent, 0);
  await naturalPlacement("panel");
  await page.evaluate(() => window.playground.canvas.editor.undo());
  await settle();
  assert.deepEqual(await state(), beforeFont, "本文サイズの変更を一度でUndo");
  await page.evaluate(() => window.playground.canvas.editor.redo());
  await settle();
  assert.deepEqual(await state(), afterFont);
  await (await panelField(page, "文字サイズ(pt)")).fill("12");
  await (await panelField(page, "文字サイズ(pt)")).press("Enter");
  await settle();
  assert.equal(getTextBody(await state(), "panel").paragraphs[0]!.marginLeft, grown.marginLeft, "小さくしても本文位置を狭めない");
  await page.evaluate(() => window.playground.canvas.formatSelection({}, { marginLeft: 304800, indent: -76200 }));

  await settle();
  assert.equal(getTextBody(await state(), "panel").paragraphs[0]!.indent, -points(6), "手動の位置指定を自動調整しない");
  assert.equal(await adjust.count(), 0, "手動の位置指定で独自の間隔調整を要求しない");
  const beforeNone = await state();
  await page.locator(".pg-properties").getByRole("radio", { name: "箇条書きなし", exact: true }).click();
  await settle();
  const plain = getTextBody(await state(), "panel").paragraphs[0]!;
  assert.deepEqual([plain.marginLeft, plain.indent, plain.level], [points(18), 0, 0]);
  assert.deepEqual(plain.inlines, getTextBody(beforeNone, "panel").paragraphs[0]!.inlines, "本文・書式を保持");
  const leftGap = await page.locator('.pg-canvas [data-element-id="panel"] .cx-text').evaluate((el) => {
    const run = el.querySelector(".cx-run:not([data-end])")!;
    return run.getBoundingClientRect().left - el.getBoundingClientRect().left - parseFloat(getComputedStyle(el).paddingLeft);
  });
  assert.ok(Math.abs(leftGap - 18) < 0.1, "箇条書き解除後は、指定していた記号位置に本文を戻す");
  await page.evaluate(() => window.playground.canvas.editor.undo());
  await settle();
  assert.deepEqual(await state(), beforeNone);
  await page.evaluate(() => window.playground.canvas.editor.redo());
  await settle();

  await select("number");
  await naturalPlacement("number");
  assert.ok((await placement("number"))[0]!.body > (await placement("number"))[0]!.margin, "長い番号は1行目の本文だけを後ろへ送る");
  assert.equal(await adjust.count(), 0, "長い番号も調整ボタンなしで描画する");
  const before = await state();
  await (await revealProperty(page.getByLabel("本文位置 (pt)", { exact: true }))).fill("80");
  await (await panelField(page, "本文位置 (pt)")).press("Enter");
  await settle();
  const after = await state();
  const paragraphs = getTextBody(after, "number").paragraphs;
  assert.equal(paragraphs[0]!.marginLeft, points(80));
  assert.equal(paragraphs[0]!.marginLeft, paragraphs[1]!.marginLeft);
  for (const p of paragraphs) assert.equal(p.marginLeft + p.indent, points(6), "記号位置を保持");
  await naturalPlacement("number");
  assert.equal(await adjust.count(), 0, "位置指定後も独自の警告を出さない");
  await page.evaluate(() => window.playground.canvas.editor.undo());
  await settle();
  assert.deepEqual(await state(), before);
  await page.evaluate(() => window.playground.canvas.editor.redo());
  await settle();
  assert.deepEqual(await state(), after);
  assert.deepEqual(loadDocument(saveDocument(after, {})).deck, after);
  const pptx = exportPptx(after);
  const copy = importPptx(pptx.data);
  const source = after.slides[0]!.elements.filter((e) => e.type === "shape");
  const imported = copy.deck.slides[0]!.elements.filter((e) => e.type === "shape");
  for (let i = 0; i < source.length; i++) {
    const original = source[i]!.text!.paragraphs,
      restored = imported[i]!.text!.paragraphs;
    assert.deepEqual(
      restored.map((p) => [p.marginLeft, p.indent, p.bullet.kind === "number" ? p.bullet.scheme : p.bullet]),
      original.map((p) => [p.marginLeft, p.indent, p.bullet.kind === "number" ? p.bullet.scheme : p.bullet]),
    );
    assert.deepEqual(bulletNumbers(restored), bulletNumbers(original));
  }
  assert.deepEqual(errors, []);
  mkdirSync("out", { recursive: true });
  writeFileSync("out/bullet-spacing.pptx", pptx.data);
  await page.screenshot({ path: "out/bullet-spacing.png" });
  console.log(
    "箇条書き位置: 解除後の行頭余白、書式変更・手動指定での位置保持、初期値、大きい記号・長い番号の描画、Undo/Redo、文書保存・PPTX往復: OK",
  );
});
