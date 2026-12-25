import assert from "node:assert/strict";
import { createDeck, createFrame, createShape, createSlide, createTable, points } from "@ptica/extension-office/model";
import { panelField, pinSlideSidebar } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1440, height: 960 }, hasTouch: true, permissions: ["clipboard-read", "clipboard-write"] });

test("context-check", async ({ context }) => {
  const url = serverURL("playground");

  const page = await context.newPage();
  page.setDefaultTimeout(10000);
  const errors: string[] = [];
  page.on("pageerror", (error) => errors.push(error.message));
  await page.goto(url);
  const deck = createDeck();
  for (let i = 0; i < 14; i++) deck.slides.push(createSlide(`s${i}`));
  deck.slides[0]!.elements.push(
    createShape("a", "rect", createFrame(points(40), points(40), points(100), points(80))),
    createShape("b", "ellipse", createFrame(points(180), points(40), points(100), points(80))),
    createTable("t", createFrame(points(40), points(200), points(300), points(150)), 2, 2),
  );
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  await pinSlideSidebar(page);
  await (await panelField(page, "表示倍率")).selectOption("fit");
  const state = () =>
    page.evaluate(() => {
      const ui = window.playground;
      return {
        deck: ui.canvas.editor.deck,
        version: ui.canvas.editor.version,
        selection: ui.canvas.state.selection,
        slide: ui.canvas.editor.deck.slides[ui.canvas.state.slideIndex]?.id,
      };
    });
  const thumb = (id: string) => page.locator(`.pg-thumb[data-slide-id="${id}"]`);
  const item = (label: string) => page.getByRole("menuitem", { name: label, exact: true });
  const object = (id: string) => page.locator(`.pg-canvas .cx-element[data-element-id="${id}"]`).first();
  const undo = async () => {
    await page.evaluate(() => window.playground.canvas.undo());
  };
  const original = await state();
  const selectedSlides = () =>
    page.locator('.pg-thumb[aria-pressed="true"]').evaluateAll((nodes) => nodes.map((node) => (node as HTMLElement).dataset.slideId));
  await thumb("s0").click();
  await thumb("s2").click({ modifiers: ["ControlOrMeta"] });
  await page.keyboard.press("ControlOrMeta+c");
  assert.ok(!(await page.evaluate(() => navigator.clipboard.readText())).includes("ptica-slides:"));
  await thumb("s4").click();
  await page.keyboard.press("ControlOrMeta+v");
  await page.waitForFunction(() => window.playground.canvas.editor.deck.slides.length === 16);
  const pastedSlides = (await state()).deck.slides.slice(5, 7);
  assert.equal(pastedSlides[0]!.elements.length, 3);
  assert.equal(pastedSlides[1]!.elements.length, 0);
  assert.deepEqual(
    await selectedSlides(),
    pastedSlides.map((s) => s.id),
  );
  assert.equal(await thumb(pastedSlides[0]!.id).evaluate((node) => node === document.activeElement), true);
  await page.keyboard.press("ControlOrMeta+x");
  await page.waitForFunction(() => window.playground.canvas.editor.deck.slides.length === 14);
  await undo();
  await undo();
  assert.deepEqual((await state()).deck, original.deck);
  await thumb("s0").click();
  await page.keyboard.press("Enter");
  const added = (await state()).deck.slides[1]!;
  assert.equal((await state()).deck.slides.length, 15, "Enterの既定クリックと重複せず1枚だけ追加する");
  assert.equal(added.masterLayoutId, deck.defaultMasterLayoutId, "元ページにレイアウトがなければ文書の既定を使う");
  assert.deepEqual(await selectedSlides(), [added.id]);
  assert.equal(await thumb(added.id).evaluate((el) => el === document.activeElement), true);
  await page.keyboard.press("Enter");
  assert.equal((await state()).deck.slides.length, 16, "新しいサムネイルから続けて追加できる");
  await undo();
  await undo();
  assert.deepEqual((await state()).deck, original.deck);
  const selectionVersion = (await state()).version;
  await thumb("s0").click();
  await thumb("s2").click({ modifiers: ["Control"] });
  assert.deepEqual(await selectedSlides(), ["s0", "s2"]);
  await thumb("s4").click({ modifiers: ["Shift"] });
  assert.deepEqual(await selectedSlides(), ["s2", "s3", "s4"]);
  await thumb("s3").click({ modifiers: ["Shift"] });
  assert.deepEqual(await selectedSlides(), ["s2", "s3"]);
  assert.equal((await state()).version, selectionVersion, "サムネイルの複数選択は文書を変更しない");
  await thumb("s0").click();
  await thumb("s2").click({ modifiers: ["Control"] });
  await thumb("s0").dragTo(thumb("s4"), { targetPosition: { x: 60, y: 80 } });
  assert.deepEqual(
    (await state()).deck.slides.slice(0, 5).map((slide) => slide.id),
    ["s1", "s3", "s4", "s0", "s2"],
  );
  assert.deepEqual(await selectedSlides(), ["s0", "s2"]);
  await undo();
  assert.deepEqual((await state()).deck, original.deck);
  await thumb("s0").click();
  await thumb("s2").click({ modifiers: ["Control"] });
  await thumb("s0").click({ button: "right" });
  assert.deepEqual(await selectedSlides(), ["s0", "s2"]);
  await item("2枚を削除").click();
  assert.deepEqual(
    (await state()).deck.slides.slice(0, 3).map((slide) => slide.id),
    ["s1", "s3", "s4"],
  );
  await undo();
  assert.deepEqual((await state()).deck, original.deck);

  await thumb("s1").click({ button: "right" });
  assert.equal((await state()).slide, "s1");
  await item("複製").click();
  assert.equal((await state()).deck.slides.length, 15);
  await undo();
  assert.deepEqual((await state()).deck, original.deck);
  await thumb("s0").click({ button: "right" });
  await item("並べ替え").click();
  assert.equal(await item("前へ").isDisabled(), true);
  await page.keyboard.press("Escape");
  assert.equal(await thumb("s0").evaluate((el) => el === document.activeElement), true);
  await page.keyboard.press("Shift+F10");
  await item("レイアウト").click();
  await item("絵で選ぶ…").click();
  const layouts = page.getByRole("dialog", { name: "レイアウトを変更", exact: true });
  await layouts.getByRole("radio", { name: "左右比較", exact: true }).click();
  assert.ok((await state()).deck.slides[0]!.masterLayoutId);
  assert.equal(await thumb("s0").evaluate((el) => el === document.activeElement), true);
  await undo();
  await thumb("s0").dragTo(thumb("s2"), { targetPosition: { x: 60, y: 80 } });
  assert.deepEqual(
    (await state()).deck.slides.slice(0, 3).map((s) => s.id),
    ["s1", "s2", "s0"],
  );
  assert.equal((await state()).slide, "s0");
  await undo();
  assert.deepEqual((await state()).deck, original.deck);
  // ドロップまで文書は変えず、一覧の端でスクロールし、キャンセルで元の状態を保つ。
  await page.locator(".pg-slides").evaluate((el) => {
    el.scrollTop = 0;
  });
  const source = (await thumb("s0").boundingBox())!,
    list = (await page.locator(".pg-slides").boundingBox())!;
  await page.mouse.move(source.x + 50, source.y + 40);
  await page.mouse.down();
  await page.mouse.move(source.x + 60, source.y + 60, { steps: 5 });
  await page.mouse.move(list.x + 60, list.y + list.height - 10, { steps: 15 });
  await page.waitForFunction(() => document.querySelector(".pg-slides")!.scrollTop > 100);
  assert.deepEqual((await state()).deck, original.deck);
  await page.keyboard.press("Escape");
  await page.mouse.up();
  assert.equal(await page.locator("[data-drop]").count(), 0);
  assert.deepEqual((await state()).deck, original.deck);
  await thumb("s0").click();
  await object("a").click({ button: "right" });
  assert.deepEqual((await state()).selection, ["a"]);
  assert.equal(await item("グループ化").isDisabled(), true);
  await item("複製").click();
  assert.equal((await state()).deck.slides[0]!.elements.length, 4);
  await undo();
  await page.evaluate(() => window.playground.canvas.select(["a", "b"]));
  await object("a").click({ button: "right" });
  assert.deepEqual((await state()).selection, ["a", "b"]);
  await item("グループ化").click();
  const grouped = (await state()).deck.slides[0]!.elements.find((el) => el.type === "group")!;
  await object(grouped.id).click({ button: "right" });
  await item("グループ解除").click();
  assert.equal((await state()).deck.slides[0]!.elements.length, 3);
  await undo();
  await undo();
  assert.deepEqual((await state()).selection, ["a", "b"], "The undo selects the elements that came back.");
  await object("a").click();
  await object("a").click({ button: "right" });
  await item("重なり順").click();
  await item("前へ").click();
  assert.deepEqual(
    (await state()).deck.slides[0]!.elements.map((el) => el.id),
    ["b", "a", "t"],
  );
  await undo();
  await object("a").click({ button: "right" });
  await item("コピー").click();
  await thumb("s1").click();
  await page.locator(".pg-canvas").click({ button: "right", position: { x: 20, y: 20 } });
  await item("貼り付け").click();
  await page.waitForFunction(() => window.playground.canvas.editor.deck.slides[1]!.elements.length === 1);
  await undo();
  await thumb("s0").click();
  const cells = page.locator('.pg-canvas [data-element-id="t"] .cx-cell');
  await cells.nth(0).click();
  await cells.nth(1).click({ modifiers: ["Shift"] });
  await cells.nth(0).click({ button: "right" });
  await item("セルを結合").click();
  const table = (await state()).deck.slides[0]!.elements.find((el) => el.type === "table")!;
  assert.equal(table.cells.length, 3);
  await undo();
  await page.evaluate(() => window.playground.canvas.select(["a"]));
  await thumb("s0").focus();
  const beforeCut = (await state()).deck;
  await page.keyboard.press("Control+x");
  assert.equal((await state()).deck.slides[0]!.id, "s1", "一覧の切り取りはスライド全体を削除する");
  await undo();
  assert.deepEqual((await state()).deck, beforeCut, "切り取りのUndoでスライド内の要素もすべて戻る");
  await thumb("s0").click();
  await page.keyboard.press("Delete");
  assert.equal((await state()).deck.slides[0]!.id, "s1", "一覧のDeleteは要素ではなくスライドを削除する");
  await undo();
  await thumb("s0").click();
  const beforeZoom = await state();
  await (await panelField(page, "表示倍率")).selectOption("1.5");
  const surface = (await page.locator(".pg-stage").boundingBox())!;
  const point = { x: surface.x + surface.width / 2, y: surface.y + surface.height / 2 };
  const position = () =>
    page.locator(".pg-canvas").evaluate((el, point) => {
      const bounds = el.getBoundingClientRect();
      return { x: (point.x - bounds.left) / bounds.width, y: (point.y - bounds.top) / bounds.height, width: bounds.width };
    }, point);
  const p0 = await position();
  await page.mouse.move(point.x, point.y);
  await page.keyboard.down("Control");
  await page.mouse.wheel(0, -120);
  await page.keyboard.up("Control");
  await page.waitForFunction(() => Number((document.querySelector('[aria-label="表示倍率"]') as HTMLSelectElement).value) > 1.5);
  const p1 = await position();
  assert.ok(p1.width > p0.width);
  assert.ok(Math.abs(p0.x - p1.x) < 0.002 && Math.abs(p0.y - p1.y) < 0.002, "拡大の基準点がカーソルからずれない");
  const zoom = await (await panelField(page, "表示倍率")).inputValue();
  await page.mouse.wheel(0, 100);
  assert.equal(await (await panelField(page, "表示倍率")).inputValue(), zoom);
  // 実際のタッチ入力で、ピンチを要素の移動と同時に確定しないことを検証する。
  const cdp = await page.context().newCDPSession(page);
  const touch = (distance: number) => [
    { x: point.x - distance, y: point.y, id: 1 },
    { x: point.x + distance, y: point.y, id: 2 },
  ];
  await cdp.send("Input.dispatchTouchEvent", { type: "touchStart", touchPoints: touch(40) });
  await cdp.send("Input.dispatchTouchEvent", { type: "touchMove", touchPoints: touch(80) });
  await cdp.send("Input.dispatchTouchEvent", { type: "touchEnd", touchPoints: [] });
  assert.ok(Number(await (await panelField(page, "表示倍率")).inputValue()) > Number(zoom));
  assert.deepEqual((await state()).deck, beforeZoom.deck, "ズームは文書・Undo履歴を変更しない");
  assert.equal((await state()).version, beforeZoom.version);
  await (await panelField(page, "表示倍率")).selectOption("fit");
  await object("a").click({ button: "right" });
  const menu = (await page.getByRole("menu", { name: "スライド編集の操作", exact: true }).boundingBox())!;
  assert.ok(menu.x >= 0 && menu.y >= 0 && menu.x + menu.width <= 1440 && menu.y + menu.height <= 960);
  await page.screenshot({ path: "out/context-menu.png" });
  assert.deepEqual(errors, []);
  console.log("操作性: スライド並べ替え・自動スクロール・右クリック・表結合・Undo・Ctrlホイール・タッチピンチが合格");
});
