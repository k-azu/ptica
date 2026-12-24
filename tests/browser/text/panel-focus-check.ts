import assert from "node:assert/strict";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  type ShapeElement,
  type TableElement,
} from "@ptica/extension-office/model";
import { openFields } from "../../playwright/editor-controls.ts";
import { measurementFonts, serverURL, test } from "../../playwright/fixtures.ts";

test.use({
  viewport: { width: 1400, height: 1000 },
  launchOptions: measurementFonts,
});

test("panel-focus-check", async ({ context }) => {
  // 文字の編集中に書式パネル・バブルを操作しても、カーソル（フォーカスと文字範囲）を保ち、続けて操作・入力できることを確かめる。

  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createTextBox(
        "t",
        createFrame(400000, 400000, 6000000, 2000000),
        createTextBody(["一行目", "二行目", "三行目"].map((t) => createParagraph([createTextRun(t)]))),
      ),
      createTable("tb", createFrame(400000, 3000000, 6000000, 1200000), 2, 2),
    ]),
  );
  const url = serverURL("playground");

  const page = await context.newPage();
  const errors: string[] = [];
  page.on("pageerror", (error) => errors.push(error.message));
  await page.goto(url);
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  // Lets the panel and the text editor take in each change before the check reads the state.
  const settle = () => page.waitForTimeout(250);
  const state = () =>
    page.evaluate(() => {
      const p = window.playground;
      const text = (p.canvas.editor.deck.slides[0]!.elements[0] as ShapeElement).text!;
      const { mode } = p.canvas.state;
      return {
        editing: mode.kind === "text" ? mode.elementId : null,
        selection: mode.kind === "text" ? mode.selection : null,
        inEditor: !!document.activeElement?.closest('[contenteditable="true"]'),
        focus: document.activeElement?.getAttribute("aria-label") ?? null,
        paragraphs: text.paragraphs.map((q) => ({
          bullet: q.bullet.kind,
          level: q.level,
          align: q.align,
          text: q.inlines.map((i) => (i.type === "text" ? i.text : "")).join(""),
        })),
      };
    });
  await page.evaluate(() => {
    const p = window.playground;
    p.canvas.select(["t"]);
    p.canvas.startEditing("t");
    p.canvas.text.setSelection(5, 5); // In the middle of the second line
  });
  await settle();
  const select = async (label: string, index: number) => {
    const field = page.getByLabel(label, { exact: true });
    await field.selectOption(await field.evaluate((n, i) => (n as HTMLSelectElement).options[i]?.value ?? "", index));
  };
  const mark = async (name: string) => {
    const choices = await openFields(page, "記号と番号を選ぶ");
    await choices.getByRole("radio", { name, exact: true }).click();
    // The choices stay open until Escape, which goes back to the text.
    await page.keyboard.press("Escape");
  };
  const steps: [string, () => Promise<void>][] = [
    ["記号の箇条書き", () => page.getByRole("radio", { name: "記号の箇条書き", exact: true }).click()],
    ["a mark in the choices of the bullets", () => mark("○")],
    ["番号の箇条書き", () => page.getByRole("radio", { name: "番号の箇条書き", exact: true }).click()],
    ["a form of the numbers", () => mark("1)")],
    ["階層を下げる", () => page.getByRole("button", { name: "箇条書きの階層を下げる", exact: true }).click()],
    ["中央揃え", () => page.locator(".pg-properties").getByRole("radio", { name: "中央揃え", exact: true }).click()],
    ["太字", () => page.locator('.pg-properties [aria-label="太字"]').locator("xpath=..").click()],
    ["the font", () => select("フォント", 1)],
    ["文字の詳細", () => page.locator('.pg-properties details[data-details="文字の詳細"] > summary').click()],
    [
      "文字サイズ（Enter）",
      async () => {
        await page.locator(".pg-inspector").getByLabel("文字の大きさ(pt)", { exact: true }).fill("24");
        await page.locator(".pg-inspector").getByLabel("文字の大きさ(pt)", { exact: true }).press("Enter");
      },
    ],
    [
      "行間（Enter）",
      async () => {
        await page.getByLabel("行間", { exact: true }).fill("150");
        await page.getByLabel("行間", { exact: true }).press("Enter");
      },
    ],
    ["a section that closes", () => page.locator('.pg-properties [data-section="text-box"] .pg-section-head').click()],
    ["a section that opens", () => page.locator('.pg-properties [data-section="text-box"] .pg-section-head').click()],
    [
      "文字の色",
      async () => {
        await page.locator(".pg-inspector").getByLabel("文字の色", { exact: true }).click();
        await page.locator(".pg-color-picker").getByRole("radio", { name: "テーマの色 アクセント 2", exact: true }).click();
        // The picker stays open for another color until Escape.
        await page.keyboard.press("Escape");
      },
    ],
    ["バブルの太字", () => page.locator('.pg-bubble [aria-label="太字"]').click()],
  ];
  for (const [name, run] of steps) {
    await run();
    await settle();
    const now = await state();
    assert.equal(now.editing, "t", `${name}: 文字の編集を続ける`);
    assert.ok(now.inEditor, `${name}: フォーカスを文字の編集に戻す（${now.focus}）`);
    assert.deepEqual(now.selection, { anchor: 5, focus: 5 }, `${name}: カーソルの位置を保つ`);
    assert.equal(now.paragraphs.length, 3, `${name}: 確定のEnterを改行として入力しない`);
  }
  let now = await state();
  assert.deepEqual(now.paragraphs[1], { bullet: "number", level: 1, align: "center", text: "二行目" });
  assert.deepEqual(now.paragraphs[0], { bullet: "none", level: 0, align: "left", text: "一行目" }, "カーソルの行だけを変える");
  await page.keyboard.type("X");
  now = await state();
  assert.equal(now.paragraphs[1]!.text, "二X行目", "操作の後もそのまま入力できる");

  // 範囲選択（一行目〜二行目）では、選んだ段落に続けて別の種類を指定できる。
  await page.evaluate(() => window.playground.canvas.text.setSelection(1, 5));
  await settle();
  await page.getByRole("radio", { name: "記号の箇条書き", exact: true }).click();
  await settle();
  now = await state();
  assert.deepEqual(now.selection, { anchor: 1, focus: 5 });
  assert.deepEqual(
    now.paragraphs.map((q) => q.bullet),
    ["char", "char", "none"],
  );
  // キーボードで選ぶときは、操作した欄にフォーカスを残す（読み上げと連続操作のため）。
  await page.getByRole("radio", { name: "記号の箇条書き", exact: true }).focus();
  await page.keyboard.press("ArrowRight");
  await settle();
  now = await state();
  assert.equal(now.focus, "番号の箇条書き");
  assert.deepEqual(
    now.paragraphs.map((q) => q.bullet),
    ["number", "number", "none"],
  );

  // A format chosen at the caret is for what is typed there next, and moving the caret drops it, as in PowerPoint.
  const panel = page.locator(".pg-properties");
  const runs = () =>
    page.evaluate(() => {
      const [paragraph] = (window.playground.canvas.editor.deck.slides[0]!.elements[0] as ShapeElement).text!.paragraphs;
      return paragraph!.inlines.map(({ style, ...inline }) => [
        inline.type === "text" ? inline.text : "",
        style.bold,
        style.size,
        style.baseline,
        style.fonts.eastAsian.value,
      ]);
    });
  const caret = async (at: number) => {
    await page.evaluate((at) => window.playground.canvas.text.setSelection(at, at), at);
    await settle();
  };
  await caret(1);
  const [[, bold, size, baseline, family]] = (await runs()) as [[string, boolean, number, number, string]];
  await panel.locator('[aria-label="太字"]').locator("xpath=..").click();
  await panel.getByLabel("文字の大きさ(pt)", { exact: true }).fill("40");
  await panel.getByLabel("文字の大きさ(pt)", { exact: true }).press("Enter");
  await select("フォント", 0);
  await panel.getByRole("radio", { name: "上付き", exact: true }).click();
  await settle();
  assert.equal(await panel.locator('[aria-label="太字"]').isChecked(), !bold, "the panel shows what is typed next");
  await page.keyboard.type("AB");
  await settle();
  assert.deepEqual(await runs(), [
    ["一", bold, size, baseline, family],
    ["AB", !bold, 4000, 30000, "major"],
    ["行目", bold, size, baseline, family],
  ]);
  await caret(4);
  await panel.locator('[aria-label="太字"]').locator("xpath=..").click();
  await page.keyboard.press("ArrowRight");
  await settle();
  assert.equal(await panel.locator('[aria-label="太字"]').isChecked(), bold);
  await page.keyboard.type("C");
  await settle();
  assert.deepEqual((await runs())[2], ["行目C", bold, size, baseline, family]);

  // 表のセルの編集でも同じ。
  await page.evaluate(() => {
    const p = window.playground;
    p.canvas.exitMode("text");
    p.canvas.select(["tb"]);
    p.canvas.startEditing("tb", { cellId: "tb.r0c0" });
  });
  await page.keyboard.type("セル");
  await settle();
  await page.locator(".pg-properties").getByRole("radio", { name: "中央揃え", exact: true }).click();
  await settle();
  await page.keyboard.type("A");
  const cell = await page.evaluate(() => {
    const p = window.playground;
    const c = (p.canvas.editor.deck.slides[0]!.elements[1] as TableElement).cells[0]!;
    const { mode } = p.canvas.state;
    return {
      editing: mode.kind === "text" ? mode.elementId : null,
      align: c.text.paragraphs[0]!.align,
      text: c.text.paragraphs[0]!.inlines.map((i) => (i.type === "text" ? i.text : "")).join(""),
    };
  });
  assert.deepEqual(cell, { editing: "tb", align: "center", text: "セルA" });
  assert.deepEqual(errors, []);
  console.log(
    "書式パネル: 文字の編集中のボタン・ラジオ・トグル・選択欄・色・タブ・詳細・数値のEnter・バブルでカーソルを保ち、続けて操作・入力できる: 合格",
  );
});
