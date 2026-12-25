import assert from "node:assert/strict";
import { mkdirSync, writeFileSync } from "node:fs";
import { masterDeck } from "../../../packages/ooxml/examples/master-deck.ts";
import { images } from "../../../packages/ooxml/examples/sample-deck.ts";
import { exportPptx, importPptx, loadDocument, officeSdk } from "../../fixtures/office-sdk.ts";
import {
  addMaster,
  addSlideWithLayout,
  chooseSlideAction,
  clickEditorButton,
  designThumb,
  editMaster,
  insertImageFile,
  insertWithTool,
  leaveMasters,
  pinSlideSidebar,
  startSection,
  takeTool,
} from "../../playwright/editor-controls.ts";
import { measurementFonts, serverURL, test } from "../../playwright/fixtures.ts";

test.use({
  viewport: { width: 1600, height: 1000 },
  launchOptions: measurementFonts,
});

test("masters-check", async ({ context }) => {
  mkdirSync("out", { recursive: true });
  const url = serverURL("playground");

  const page = await context.newPage();
  page.setDefaultTimeout(10000);
  const errors: string[] = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.goto(url);
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), masterDeck());
  await pinSlideSidebar(page);
  const deckNow = () => page.evaluate(() => window.playground.canvas.editor.deck);
  const shown = () => page.evaluate(() => window.playground.canvas.state.slideId);
  const effect = page.locator(".pg-design-effect");
  const from = await shown();
  await editMaster(page);
  await page.getByRole("group", { name: "マスター編集", exact: true }).waitFor();
  assert.equal(await page.locator("dialog[open]").count(), 0);
  assert.equal(await designThumb(page, "共通").getAttribute("aria-current"), "true");
  for (const width of [320, 760, 1000, 1600]) {
    await page.setViewportSize({ width, height: 1000 });
    // The parts settle a moment after the width changed.
    await page.waitForFunction(() => {
      const box = (selector: string) => document.querySelector(selector)!.getBoundingClientRect();
      const [workspace, footer, back] = [".pg-workspace", ".pg-footer", ".pg-way-back .pg-primary"].map(box);
      const effect = document.querySelector(".pg-design-effect")!;
      const count = effect.lastElementChild!;
      const words = effect.firstElementChild!.getBoundingClientRect();
      const inspector = document.querySelector<HTMLElement>(".pg-inspector")!;
      // The panel lies over a small editor. Beside a larger one no empty column is left where it was.
      const end = innerWidth >= 640 && inspector.checkVisibility() ? inspector.getBoundingClientRect().left : innerWidth;
      return (
        document.documentElement.scrollWidth <= innerWidth &&
        Math.abs(workspace!.right - end) < 1 &&
        back!.right <= innerWidth &&
        count.scrollWidth <= Math.ceil(count.getBoundingClientRect().width) &&
        Math.abs(count.getBoundingClientRect().bottom - effect.getBoundingClientRect().bottom) < 1 &&
        (innerWidth < 1600 || words.top === count.getBoundingClientRect().top) &&
        footer!.right <= innerWidth
      );
    });
  }
  await takeTool(page, "入力枠", "本文");
  await page.getByLabel("書式と案内の文を編集する段", { exact: true }).selectOption("2");
  const sizeField = page.locator(".pg-inspector").getByLabel("文字の大きさ(pt)", { exact: true });
  await sizeField.fill("25");
  await sizeField.press("Tab");
  await page.screenshot({ path: "out/master-level-style.png" });
  await designThumb(page, "共通").focus();
  await page.evaluate(() => window.playground.canvas.select([]));
  await page.getByLabel("アクセント 1", { exact: true }).fill("#123456");
  const font = page.getByLabel("本文 日本語フォント", { exact: true });
  await page.locator('[aria-label="本文 日本語フォント"][aria-busy="false"]').waitFor();
  const fontValue = await font.evaluate(
    (select) =>
      [...(select as HTMLSelectElement).options].find((o) => !o.disabled && o.value !== (select as HTMLSelectElement).value)!.value,
  );
  await font.selectOption(fontValue);

  // A new placeholder is selected, and moves with the pointer like anything else, on the layout and on its slides.
  await designThumb(page, "タイトルと画像").click();
  assert.match((await effect.textContent())!, /^ここで変えると、このレイアウトの\d+枚が変わる$/);
  await takeTool(page, "入力枠", "本文");
  const [added] = await page.evaluate(() => window.playground.canvas.state.selection);
  const placeholder = async () => (await deckNow()).masterLayouts![0]!.elements.find(({ id }) => id === added)!;
  const onSlide = async () => (await deckNow()).slides[0]!.elements.find((el) => el.placeholder?.sourceId === added)!;
  const { frame } = await placeholder();
  assert.deepEqual((await onSlide()).frame, frame);
  const at = (await page.locator(`.pg-canvas .cx-element[data-element-id="${added}"]`).boundingBox())!;
  await page.mouse.move(at.x + at.width - 20, at.y + at.height - 20);
  await page.mouse.down();
  await page.mouse.move(at.x + at.width - 60, at.y + at.height - 40, { steps: 4 });
  await page.mouse.up();
  assert.ok((await placeholder()).frame.x < frame.x);
  assert.deepEqual((await onSlide()).frame, (await placeholder()).frame, "The slides of the layout follow it");
  await page.keyboard.press("Control+z");
  await page.keyboard.press("Control+z");
  assert.equal(await placeholder(), undefined);
  assert.equal(await shown(), (await deckNow()).masterLayouts![0]!.id);

  // Its own prompt shows on the canvas, and on an empty placeholder of a slide.
  const [title] = (await deckNow()).masterLayouts![0]!.elements;
  await page.locator(`.pg-canvas .cx-element[data-element-id="${title!.id}"]`).dblclick();
  await page.locator('.pg-canvas [contenteditable="true"]').waitFor();
  await page.keyboard.type("題名を書く");
  await page.keyboard.press("Escape");
  await page.locator(".pg-canvas .cx-text", { hasText: "題名を書く" }).waitFor();
  assert.equal(await page.getByLabel("案内の文", { exact: true }).inputValue(), "題名を書く");

  await designThumb(page, "共通").click();
  await insertImageFile(page, { name: "logo.png", mimeType: "image/png", buffer: Buffer.from(images.gradient!) });
  await page.locator(".pg-canvas img").waitFor();
  await page.keyboard.press("Control+z");
  await page.locator(".pg-canvas img").waitFor({ state: "detached" });
  await page.keyboard.press("Control+Shift+z");
  await page.locator(".pg-canvas img").waitFor();
  await designThumb(page, "タイトルと画像").click();
  await page.locator(".pg-canvas [data-master-graphic] img").waitFor();
  await designThumb(page, "未使用のレイアウト").click({ button: "right" });
  await page.getByRole("menuitem", { name: "名前を変更", exact: true }).click();
  await page.locator(".pg-designs").getByRole("textbox", { name: "レイアウト名", exact: true }).fill("本文用レイアウト");
  await page.keyboard.press("Enter");
  assert.equal(await effect.textContent(), "このレイアウトのスライドはない");
  await designThumb(page, "共通").click();
  await page.locator(".pg-canvas img").waitFor();
  await page.screenshot({ path: "out/master-editing.png" });
  await page.locator(".pg-canvas").focus();
  await page.keyboard.press("Escape");
  assert.equal(await shown(), from, "The last Escape leads back to the slide from before");
  const saved = await deckNow();
  const styledBody = saved.masters![0]!.elements.find((el) => el.placeholder?.kind === "body")!;
  assert.ok(styledBody.type === "shape");
  assert.equal(styledBody.text!.paragraphs.find((p) => p.level === 2)!.endStyle.size, 2500);
  assert.equal(styledBody.text!.paragraphs[0]!.endStyle.size, 1800);
  assert.equal(saved.masters![0]!.theme!.colors.accent1, "123456");
  assert.equal(saved.masters![0]!.theme!.fonts.minor.eastAsian, fontValue);
  assert.equal(saved.theme.colors.accent1, masterDeck().theme.colors.accent1);
  assert.equal(saved.masterLayouts![1]!.name, "本文用レイアウト");
  // The name of the layout is one step after the image.
  await page.evaluate(() => window.playground.canvas.undo());
  assert.equal(await page.locator(".pg-canvas [data-master-graphic] img").count(), 1);
  await page.evaluate(() => {
    const ui = window.playground;
    ui.canvas.undo();
  });
  assert.equal(await page.locator(".pg-canvas [data-master-graphic] img").count(), 0);
  await page.evaluate(() => {
    const ui = window.playground;
    ui.canvas.redo();
    ui.canvas.redo();
    ui.canvas.selectSlide(1);
  });
  assert.equal(await page.locator(".pg-canvas [data-master-graphic] img").count(), 1);
  await startSection(page, page.locator('.pg-thumb[aria-current="true"]'), "本文");
  const heading = page.getByRole("button", { name: "セクション: 本文 1枚", exact: true });
  await heading.click();
  assert.equal(await page.locator(".pg-thumb[hidden]").count(), 1);
  await heading.click();
  const picture = page.locator(".pg-canvas .cx-element").filter({ hasText: "ダブルクリックして画像を挿入" });
  const pictureChooser = page.waitForEvent("filechooser");
  await picture.dblclick({ position: { x: 10, y: 20 } });
  await (await pictureChooser).setFiles({ name: "photo.png", mimeType: "image/png", buffer: Buffer.from(images.gradient!) });
  await page.locator(".pg-canvas .cx-element:not([data-master-graphic]) img").waitFor();
  await chooseSlideAction(page, "レイアウト", "レイアウトの形に戻す");
  assert.equal(await page.locator(".pg-canvas .cx-element:not([data-master-graphic]) img").count(), 1);
  const result = await page.evaluate(() => {
    const ui = window.playground;
    return {
      deck: ui.canvas.editor.deck,
      images: Object.fromEntries(ui.canvas.editor.deck.assets.map((a) => [a.id, Array.from(ui.canvas.images.bytes(a.id)!)])),
    };
  });
  const media = Object.fromEntries(Object.entries(result.images).map(([id, bytes]) => [id, Uint8Array.from(bytes)]));
  const bytes = officeSdk.saveDocument(result.deck, media);
  assert.deepEqual(loadDocument(bytes).deck, result.deck);
  const pptx = await exportPptx(result.deck, { resolveAsset: (a) => media[a.id]! });
  const imported = importPptx(pptx.data);
  assert.deepEqual(imported.diagnostics, []);
  assert.equal(imported.deck.sections!.length, 2);
  assert.equal(imported.deck.masters!.flatMap((m) => m.elements).filter((el) => el.type === "image").length, 1);
  writeFileSync("out/masters.ptica", bytes);
  writeFileSync("out/masters.pptx", pptx.data);
  const withNotes = structuredClone(result.deck);
  withNotes.slides[0]!.notes = "マスターとノートの接続確認\n日本語 & <説明> 😀";
  writeFileSync("out/masters-notes.pptx", (await exportPptx(withNotes, { resolveAsset: (a) => media[a.id]! })).data);
  await page.screenshot({ path: "out/masters.png" });
  await editMaster(page);
  await addMaster(page, "標準マスターを追加");
  await designThumb(page, "左右比較").click({ button: "right" });
  await page.getByRole("menuitem", { name: "既定にする", exact: true }).click();
  await leaveMasters(page);
  const configured = await page.evaluate(() => window.playground.canvas.editor.deck);
  const comparison = configured.masterLayouts!.find((l) => l.name === "左右比較")!;
  assert.deepEqual(configured.slides, result.deck.slides);
  assert.equal(configured.defaultMasterLayoutId, comparison.id);
  assert.equal(loadDocument(officeSdk.saveDocument(configured, media)).deck.defaultMasterLayoutId, comparison.id);
  await clickEditorButton(page, "レイアウトから追加");
  const add = page.getByRole("dialog", { name: "レイアウトから追加", exact: true });
  assert.equal(await add.locator("select").count(), 0);
  await page.screenshot({ path: "out/layout-picker.png" });
  await page.keyboard.press("Escape");
  const index = await page.evaluate(() => window.playground.canvas.state.slideIndex);
  const { masterLayoutId } = configured.slides[index]!;
  await clickEditorButton(page, "スライドを追加");
  await chooseSlideAction(page, "スライドを追加");
  const addedDeck = await deckNow();
  assert.deepEqual(
    addedDeck.slides.slice(index, index + 3).map((slide) => slide.masterLayoutId),
    [masterLayoutId, masterLayoutId, masterLayoutId],
    "A slide gets the layout of the one before it, also when the default of the document is another",
  );
  assert.equal(addedDeck.slides.length, configured.slides.length + 2);
  await addSlideWithLayout(page, "画像と説明");
  const explicit = await page.evaluate(() => window.playground.canvas.editor.deck);
  assert.equal(explicit.defaultMasterLayoutId, comparison.id);
  assert.equal(
    explicit.slides.filter((s) => explicit.masterLayouts!.find((l) => l.id === s.masterLayoutId)?.name === "画像と説明").length,
    1,
  );
  writeFileSync("out/layout-defaults.ptica", officeSdk.saveDocument(explicit, media));
  // 上でテーマに選んだフォントは描画環境で変わるので、フォントの置き換わりの診断はここでは見ない。
  const exported = await exportPptx(explicit, { resolveAsset: (a) => media[a.id]!, fonts: false });
  assert.deepEqual(
    exported.diagnostics.map((d) => d.code),
    ["default-layout-not-exported"],
  );
  writeFileSync("out/layout-defaults.pptx", exported.data);
  await editMaster(page);
  await addMaster(page, "別のファイルから取り込む…");
  const importing = page.getByRole("dialog", { name: "別のファイルからマスターを取り込む", exact: true });
  const sourceChooser = page.waitForEvent("filechooser");
  await importing.getByRole("button", { name: "Pticaファイルを選ぶ", exact: true }).click();
  await (await sourceChooser).setFiles({ name: "source.ptica", mimeType: "application/zip", buffer: Buffer.from(bytes) });
  await importing.getByRole("checkbox", { name: "取り込む: 共通", exact: true }).check();
  await page.screenshot({ path: "out/master-import.png" });
  await importing.getByRole("button", { name: "選んだマスターを取り込む", exact: true }).click();
  await importing.waitFor({ state: "detached" });
  await page.locator(".pg-canvas img").waitFor();
  await leaveMasters(page);
  const copied = await page.evaluate(() => {
    const ui = window.playground;
    return {
      deck: ui.canvas.editor.deck,
      images: Object.fromEntries(ui.canvas.editor.deck.assets.map((a) => [a.id, Array.from(ui.canvas.images.bytes(a.id)!)])),
    };
  });
  assert.deepEqual(copied.deck.slides, explicit.slides);
  assert.equal(copied.deck.defaultMasterLayoutId, explicit.defaultMasterLayoutId);
  assert.equal(copied.deck.masters!.length, explicit.masters!.length + 1);
  assert.equal(copied.deck.masterLayouts!.length, explicit.masterLayouts!.length + 2);
  assert.equal(copied.deck.assets.length, explicit.assets.length + 1);
  const copiedImages = Object.fromEntries(Object.entries(copied.images).map(([id, data]) => [id, Uint8Array.from(data)]));
  assert.deepEqual(loadDocument(officeSdk.saveDocument(copied.deck, copiedImages)).deck, copied.deck);
  const native = await exportPptx(copied.deck, { resolveAsset: (a) => copiedImages[a.id]! });
  writeFileSync("out/master-import.pptx", native.data);
  const reloaded = importPptx(native.data);
  assert.deepEqual(reloaded.diagnostics, []);
  assert.equal(reloaded.deck.masters!.filter((m) => m.name === "共通").length, 2);
  assert.equal(reloaded.deck.masterLayouts!.length, copied.deck.masterLayouts!.length);
  await page.evaluate(() => window.playground.canvas.undo());
  assert.deepEqual(await page.evaluate(() => window.playground.canvas.editor.deck), explicit);
  await page.evaluate(() => window.playground.canvas.redo());
  assert.deepEqual(await page.evaluate(() => window.playground.canvas.editor.deck), copied.deck);
  await editMaster(page);
  await page.locator(`[data-design-id="${copied.deck.masters!.at(-1)!.id}"] .pg-thumb`).click({ button: "right" });
  const masterMenu = page.getByRole("menu", { name: "マスターの操作", exact: true });
  await masterMenu.waitFor();
  await page.screenshot({ path: "out/master-context-menu.png" });
  await masterMenu.getByRole("menuitem", { name: "マスターとレイアウト2個を削除", exact: true }).click();
  await leaveMasters(page);
  const removed = await page.evaluate(() => window.playground.canvas.editor.deck);
  assert.deepEqual(removed.masters, explicit.masters);
  assert.deepEqual(removed.masterLayouts, explicit.masterLayouts);
  assert.equal(removed.defaultMasterLayoutId, explicit.defaultMasterLayoutId);
  await page.evaluate(() => window.playground.canvas.undo());
  assert.deepEqual(await page.evaluate(() => window.playground.canvas.editor.deck), copied.deck);
  await insertWithTool(page, "テキスト");
  const input = page.locator('.pg-canvas [contenteditable="true"]');
  await input.waitFor();
  const box = page.locator('.pg-canvas .cx-element:has([contenteditable="true"])');
  assert.equal(await box.locator(".cx-placeholder-prompt").count(), 0);
  const emptyId = await box.getAttribute("data-element-id");
  const beforeInput = await page.evaluate((id) => {
    const ui = window.playground;
    return ui.canvas.editor.deck.slides.flatMap((s) => s.elements).find((el) => el.id === id)!;
  }, emptyId);
  assert.ok(beforeInput.frame.cx < 1000000, "空の通常テキストは1文字分に縮める");
  await input.dispatchEvent("compositionstart", { data: "" });
  assert.equal(await box.locator(".cx-placeholder-prompt").count(), 0);
  await input.dispatchEvent("compositionend", { data: "" });
  assert.equal(await box.locator(".cx-placeholder-prompt").count(), 0);
  await input.press("A");
  await box.locator(".cx-placeholder-prompt").waitFor({ state: "detached" });
  await input.press("Escape");
  const textData = await page.evaluate((id) => {
    const ui = window.playground;
    return ui.canvas.editor.deck.slides.flatMap((s) => s.elements).find((el) => el.id === id)!;
  }, emptyId);
  assert.ok(textData.type === "shape");
  assert.equal(textData.text!.paragraphs[0]!.inlines[0]!.type === "text" && textData.text!.paragraphs[0]!.inlines[0]!.text, "A");
  assert.deepEqual(errors, []);
  console.log("マスター編集・画像・入力枠・セクション・保存・PPTX往復: 成功");
});
