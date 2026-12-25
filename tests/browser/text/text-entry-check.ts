import assert from "node:assert/strict";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  type ShapeElement,
} from "@ptica/extension-office/model";
import { expect } from "playwright/test";
import { clickEditorButton, insertWithTool, panelField, settled } from "../../playwright/editor-controls.ts";
import { measurementFonts, serverURL, test } from "../../playwright/fixtures.ts";

test.use({
  viewport: { width: 1800, height: 1200 },
  // Playwright hides the scroll bars, which a check below presses.
  launchOptions: { ...measurementFonts, ignoreDefaultArgs: ["--hide-scrollbars"] },
});

test("空のテキストボックスの寸法・移動・書式・再入力", async ({ context }) => {
  const page = await context.newPage();
  await page.goto(serverURL("playground"));
  await clickEditorButton(page, "スライドを追加");
  await insertWithTool(page, "テキスト");
  await page.evaluate(() => document.fonts.ready);
  const id = await page.evaluate(() => window.playground.canvas.state.selection[0]!);
  const state = () =>
    page.evaluate((id) => {
      const ui = window.playground;
      return ui.canvas.editor.deck.slides[ui.canvas.state.slideIndex]!.elements.find((el) => el.id === id) as ShapeElement;
    }, id);
  const move = page.getByRole("button", { name: "テキストボックスを移動", exact: true });
  const empty = await state();
  assert.equal(empty.text!.paragraphs[0]!.inlines.length, 0);
  assert.equal(empty.frame.cx, empty.text!.paragraphs[0]!.endStyle.size * 127 + empty.text!.insets.left + empty.text!.insets.right);
  assert.ok(empty.frame.cy > empty.text!.insets.top + empty.text!.insets.bottom);
  assert.equal(await page.locator(`.pg-canvas [data-element-id="${id}"] .cx-placeholder-prompt`).count(), 0);
  await move.click();
  await page.keyboard.press("Enter");
  assert.equal(await page.locator('[contenteditable="true"]').evaluate((el) => el === document.activeElement), true);
  await page.evaluate(() => window.playground.canvas.text.format({ size: 3600 }));
  const large = await state();
  assert.equal(large.text!.paragraphs[0]!.endStyle.size, 3600);
  assert.equal(large.frame.cx, 3600 * 127 + large.text!.insets.left + large.text!.insets.right);
  assert.ok(large.frame.cy > empty.frame.cy);
  await page.keyboard.press("Control+z");
  assert.deepEqual(await state(), empty);
  await page.keyboard.press("Control+Shift+z");
  assert.deepEqual(await state(), large);
  await page.keyboard.insertText("本文を入力");
  assert.equal(await move.count(), 0);
  const typed = await state();
  await page.keyboard.press("Control+a");
  await page.keyboard.press("Backspace");
  assert.deepEqual((await state()).frame, large.frame);
  assert.equal(await move.count(), 1);
  await page.keyboard.press("Control+z");
  assert.deepEqual(await state(), typed);
  await page.keyboard.press("Control+Shift+z");
  const cleared = await state();
  const cdp = await context.newCDPSession(page);
  await cdp.send("Input.imeSetComposition", { text: "にほんご", selectionStart: 4, selectionEnd: 4 });
  await move.dispatchEvent("pointerdown", { button: 0, pointerId: 1 });
  assert.deepEqual(await state(), cleared, "IME中に移動で文書を変えない");
  assert.equal(await page.locator('[contenteditable="true"]').evaluate((el) => el === document.activeElement), true);
  await cdp.send("Input.imeSetComposition", { text: "", selectionStart: 0, selectionEnd: 0 });
  await page.keyboard.press("Escape");
  for (const zoom of [0.5, 1, 2]) {
    await page.evaluate((zoom) => window.playground.canvas.view.setZoom(zoom), zoom);
    await move.scrollIntoViewIfNeeded();
    const box = (await move.boundingBox())!;
    assert.ok(Math.abs(box.width - 24) < 0.1 && Math.abs(box.height - 24) < 0.1, "ズームによらず24画面px");
    const before = await state();
    const canvas = (await page.locator(".pg-canvas").boundingBox())!;
    const emuPerPixel =
      (await page.evaluate(() => {
        const ui = window.playground;
        return ui.canvas.editor.deck.slideSize.cx;
      })) / canvas.width;
    await page.keyboard.down("Alt");
    await page.mouse.move(box.x + 12, box.y + 12);
    await page.mouse.down();
    await page.mouse.move(box.x + 42, box.y + 32, { steps: 5 });
    await page.mouse.up();
    await page.keyboard.up("Alt");
    const moved = await state();
    assert.deepEqual(moved.frame, {
      ...before.frame,
      x: before.frame.x + Math.round(30 * emuPerPixel),
      y: before.frame.y + Math.round(20 * emuPerPixel),
    });
    await page.keyboard.press("Control+z");
    assert.deepEqual(await state(), before);
    await page.keyboard.press("Control+Shift+z");
    assert.deepEqual(await state(), moved);
    const next = (await move.boundingBox())!;
    await page.mouse.move(next.x + 12, next.y + 12);
    await page.mouse.down();
    await page.mouse.move(next.x + 42, next.y + 32, { steps: 5 });
    await page.keyboard.press("Escape");
    await page.mouse.up();
    assert.deepEqual(await state(), moved, "移動をEscapeで取り消す");
  }
  await page.evaluate(() => window.playground.canvas.view.setZoom(1));
  await page.screenshot({ path: "out/empty-text-box.png" });
  await page.keyboard.press("Escape");
  assert.ok(await state(), "選択解除しても空の枠を保持");
  await page.evaluate((id) => window.playground.canvas.select([id]), id);
  assert.equal(await move.count(), 1);
  await page.keyboard.press("Enter");
  await cdp.send("Input.imeSetComposition", { text: "にほんご", selectionStart: 4, selectionEnd: 4 });
  await cdp.send("Input.insertText", { text: "日本語" });
  assert.equal((await state()).text!.paragraphs[0]!.inlines[0]!.type, "text");
  await move.waitFor({ state: "detached" });
});

test("moves over and deletes a grapheme cluster as one character", async ({ context }) => {
  const page = await context.newPage();
  await page.goto(serverURL("playground"));
  await clickEditorButton(page, "スライドを追加");
  await insertWithTool(page, "テキスト");
  const text = () =>
    page.evaluate(() => {
      const pg = window.playground;
      const shape = pg.canvas.editor.deck.slides[pg.canvas.state.slideIndex]!.elements[0] as ShapeElement;
      return shape.text!.paragraphs.map((p) => p.inlines.map((i) => (i.type === "text" ? i.text : "\n")).join("")).join("\n");
    });
  // An emoji ZWJ sequence, a flag, an ideographic variation sequence and a kana with a combining mark.
  for (const cluster of ["\u{1F468}\u200D\u{1F469}\u200D\u{1F467}", "\u{1F1EF}\u{1F1F5}", "\u845B\u{E0100}", "\u304B\u309A"]) {
    await page.keyboard.insertText(`a${cluster}b`);
    await page.keyboard.press("ArrowLeft");
    await page.keyboard.press("Backspace");
    assert.equal(await text(), "ab", `Backspace deletes ${JSON.stringify(cluster)} whole`);
    await page.keyboard.insertText(cluster);
    await page.keyboard.press("ArrowLeft");
    await page.keyboard.press("Delete");
    assert.equal(await text(), "ab", `Delete deletes ${JSON.stringify(cluster)} whole`);
    await page.keyboard.insertText(cluster);
    await page.keyboard.press("ArrowLeft");
    await page.keyboard.press("Shift+ArrowRight");
    await page.keyboard.insertText("c");
    assert.equal(await text(), "acb", `Shift+ArrowRight selects ${JSON.stringify(cluster)} whole`);
    await page.keyboard.press("Control+a");
    await page.keyboard.press("Backspace");
  }
});

test("starts the text of a text box, a shape and a cell with the same keys, and takes no letter for a tool or a zoom", async ({ page }) => {
  await page.goto(serverURL("playground"));
  const deck = createEmptyDeck();
  const text = createTextBody([createParagraph([createTextRun("前")])]);
  deck.slides = [
    createSlide("s", [
      createTextBox("t", createFrame(400000, 400000, 3000000, 900000), structuredClone(text)),
      createShape("round", "ellipse", createFrame(4000000, 400000, 3000000, 1500000), { text: structuredClone(text) }),
      createTable("table", createFrame(400000, 3000000, 6000000, 1200000), 2, 2),
    ]),
  ];
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  const node = (id: string) => page.locator(`.pg-canvas .cx-slide [data-element-id="${id}"]`).first();
  const cell = page.locator('.pg-canvas [data-cell-id="table.r1c1"]');
  const edited = page.locator('.pg-canvas [contenteditable="true"]');
  const zoom = await page.evaluate(() => window.playground.canvas.state.view.zoom);
  for (const [target, before] of [
    [node("t"), "前"],
    [node("round"), "前"],
    [cell, ""],
  ] as const) {
    let shown: string = before;
    for (const typed of [" T", "1", "+", "r"]) {
      // Pressed at its edge, a thing is selected and not its text.
      const box = (await target.boundingBox())!;
      await page.mouse.click(box.x + box.width / 2, box.y + 4);
      await page.keyboard.type(typed);
      shown += typed;
      await expect(edited).toHaveText(shown, { useInnerText: true });
      await page.keyboard.press("Escape");
      await page.keyboard.press("Escape");
      await page.keyboard.press("Escape");
    }
    for (const key of ["Enter", "F2"]) {
      const box = (await target.boundingBox())!;
      await page.mouse.click(box.x + box.width / 2, box.y + 4);
      await page.keyboard.press(key);
      await expect(edited).toBeFocused();
      await expect(edited).toHaveText(shown, { useInnerText: true });
      await page.keyboard.press("Escape");
    }
  }
  assert.equal(await page.evaluate(() => window.playground.canvas.state.view.zoom), zoom);
  await node("round").click();
  await page.keyboard.press("Control+=");
  assert.ok((await page.evaluate(() => window.playground.canvas.state.view.zoom)) > zoom);
  await page.keyboard.press("Control+2");
  const box = (await node("round").boundingBox())!;
  const stage = (await page.locator(".pg-stage").boundingBox())!;
  assert.ok(box.width > stage.width * 0.7 || box.height > stage.height * 0.7, "Ctrl+2 shows what is selected as large as it fits");
});

test("goes on with the text while the person zooms, scrolls, searches or uses the footer", async ({ page }) => {
  await page.goto(serverURL("playground"));
  const deck = createEmptyDeck();
  const text = (...lines: string[]) => createTextBody(lines.map((line) => createParagraph([createTextRun(line)])));
  deck.slides = [
    createSlide("s", [
      createTextBox("t", createFrame(400000, 400000, 6000000, 2000000), text("一行目", "二行目")),
      createTextBox("far", createFrame(9000000, 5500000, 2500000, 900000), text("右下の枠")),
    ]),
    createSlide("next"),
  ];
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  const edited = page.locator('.pg-canvas [contenteditable="true"]');
  const zoom = () => page.evaluate(() => window.playground.canvas.state.view.zoom);
  const footer = page.locator(".pg-footer");
  let typed = "";
  /** The person types on where they were, without a press in the text. */
  const typesOn = async (what: string) => {
    await expect(edited, `${what}: the text has the focus`).toBeFocused();
    await page.keyboard.type("x");
    typed += "x";
    await expect(edited, what).toContainText(`右下${typed}の枠`);
  };
  await page.locator('.pg-canvas [data-element-id="far"]').dblclick();
  await page.evaluate(() => window.playground.canvas.text.setSelection(2, 2));
  await typesOn("a double click");

  const before = await zoom();
  await footer.getByRole("button", { name: "拡大", exact: true }).click();
  assert.ok((await zoom()) > before);
  await typesOn("the zoom button");
  // The slide grew away from the corner, and the caret stays in view.
  await expect(edited).toBeInViewport();
  await footer.getByRole("combobox", { name: "表示倍率" }).selectOption({ label: "200%" });
  assert.equal(await zoom(), 2);
  await page.evaluate(() => window.playground.canvas.focus());
  await typesOn("the zoom list");
  await expect(edited).toBeInViewport();
  const box = (await edited.boundingBox())!;
  await page.mouse.move(box.x + 20, box.y + 10);
  await page.keyboard.down("Control");
  await page.mouse.wheel(0, 100);
  await page.keyboard.up("Control");
  await expect.poll(zoom).toBeLessThan(2);
  await typesOn("Ctrl and the wheel");

  const stage = page.locator(".pg-stage");
  const surface = (await stage.boundingBox())!;
  const scrolled = () => stage.evaluate((node) => node.scrollTop);
  await page.evaluate(() => window.playground.canvas.view.setZoom(3));
  const top = await scrolled();
  assert.ok(top > 0);
  const thumb = await stage.evaluate((node) => (node.scrollTop + node.clientHeight / 2) / node.scrollHeight);
  await page.mouse.move(surface.x + surface.width - 6, surface.y + surface.height * thumb);
  await page.mouse.down();
  await page.mouse.move(surface.x + surface.width - 6, surface.y, { steps: 3 });
  await page.mouse.up();
  assert.notEqual(await scrolled(), top, "the scroll bar moves the view");
  await typesOn("the scroll bar");
  // Past the end of the slide, the wheel does not go on to the next one.
  await page.mouse.move(surface.x + 20, surface.y + surface.height / 2);
  for (let i = 0; i < 20; i++) await page.mouse.wheel(0, 400);
  await page.waitForTimeout(300);
  await typesOn("the wheel");
  await page.setViewportSize({ width: 1300, height: 900 });
  await settled(page);
  await typesOn("a smaller window");

  await page.keyboard.press("Control+f");
  await expect(page.getByRole("textbox", { name: "検索する文字" })).toBeFocused();
  await page.keyboard.press("Escape");
  await typesOn("the search box");
  await page.keyboard.press("Escape");
  await expect(edited).toHaveCount(0);
  assert.deepEqual(await page.evaluate(() => window.playground.canvas.state.selection), ["far"]);
});

test("text-entry-check", async ({ context }) => {
  const url = serverURL("playground");

  const page = await context.newPage();
  const errors: string[] = [];
  page.on("pageerror", (error) => errors.push(error.message));
  await page.goto(url);
  await clickEditorButton(page, "スライドを追加");
  await insertWithTool(page, "テキスト");
  const state = () =>
    page.evaluate(() => {
      const pg = window.playground;
      const shape = pg.canvas.editor.deck.slides[pg.canvas.state.slideIndex]!.elements[0] as ShapeElement;
      const { mode } = pg.canvas.state;
      return {
        shape,
        editing: mode.kind === "text" ? mode.elementId : null,
        selection: pg.canvas.state.selection,
        text: shape.text!.paragraphs.map((p) => p.inlines.map((i) => (i.type === "text" ? i.text : "\n")).join("")).join("\n"),
      };
    });
  assert.equal((await state()).text, "", "仮の文字を文書へ保存しない");
  assert.equal(await page.locator('[contenteditable="true"]').evaluate((n) => n === document.activeElement), true);
  await page.keyboard.type("abc");
  assert.equal((await state()).text, "abc", "作成直後から入力できる");
  await page.keyboard.press("Escape");
  assert.equal((await state()).editing, null);
  await page.keyboard.type("DEF");
  assert.equal((await state()).text, "abcDEF", "選択中の図形は最初の1文字も含めて末尾へ入力する");
  await page.keyboard.press("Escape");
  await page.keyboard.press("Enter");
  assert.equal((await state()).text, "abcDEF", "Enterで編集開始しても改行は挿入しない");
  await page.keyboard.press("Escape");
  await page.evaluate(() =>
    document.activeElement!.dispatchEvent(new KeyboardEvent("keydown", { key: "Process", keyCode: 229, bubbles: true })),
  );
  const cdp = await page.context().newCDPSession(page);
  await cdp.send("Input.imeSetComposition", { text: "にほんご", selectionStart: 4, selectionEnd: 4 });
  assert.equal((await state()).text, "abcDEF", "変換中は文書を変更しない");
  await cdp.send("Input.insertText", { text: "日本語" });
  await page.waitForFunction(() => window.playground.canvas.editor.deck.slides.at(-1)!.elements[0]!.type === "shape");
  assert.equal((await state()).text, "abcDEF日本語");
  await page.keyboard.press("Escape");
  const beforeNudge = (await state()).shape.frame.x;
  await page.keyboard.press("ArrowRight");
  assert.equal((await state()).editing, null);
  assert.ok((await state()).shape.frame.x > beforeNudge);
  await (await panelField(page, "スライド編集領域")).focus();
  await page.keyboard.press("Control+b");
  assert.ok(
    (await state()).shape.text!.paragraphs[0]!.inlines.every((i) => i.style.bold),
    "選択状態でも太字にする",
  );
  await page.keyboard.press("Enter");
  await page.keyboard.press("Control+a");
  await page.keyboard.press("Control+i");
  await page.keyboard.press("Control+u");
  const underlined = (await state()).shape;
  assert.ok(
    underlined.text!.paragraphs[0]!.inlines.every((i) => i.style.italic && i.style.underline === "single"),
    JSON.stringify(await state()),
  );
  await page.keyboard.press("Control+z");
  assert.ok((await state()).shape.text!.paragraphs[0]!.inlines.every((i) => i.style.italic && i.style.underline === "none"));
  await page.keyboard.press("Control+Shift+z");
  assert.deepEqual((await state()).shape, underlined);
  await page.keyboard.press("Escape");
  await (await panelField(page, "位置X(cm)")).focus();
  await page.keyboard.press("Control+a");
  await page.keyboard.type("2");
  assert.equal((await state()).editing, null, "プロパティ欄の入力では本文編集を始めない");
  assert.equal((await state()).text, "abcDEF日本語");
  await (await panelField(page, "位置X(cm)")).press("Enter");
  await (await panelField(page, "スライド編集領域")).focus();
  await page.keyboard.press("Control+d");
  const count = () =>
    page.evaluate(() => {
      const pg = window.playground;
      return pg.canvas.editor.deck.slides[pg.canvas.state.slideIndex]!.elements.length;
    });
  assert.equal(await count(), 2);
  await page.keyboard.press("Control+z");
  assert.equal(await count(), 1);
  await page.keyboard.press("Control+y");
  assert.equal(await count(), 2);
  await page.evaluate(() => {
    const pg = window.playground;
    pg.canvas.select(pg.canvas.editor.deck.slides[pg.canvas.state.slideIndex]!.elements.map((e) => e.id));
  });
  await page.keyboard.type("x");
  assert.equal((await state()).editing, null, "複数選択時には勝手に1つを編集しない");
  assert.deepEqual(errors, []);
  console.log("文字入力: 作成直後・選択からの末尾入力・IME・書式ショートカット・Undo/Redo・プロパティ入力が合格");
});
