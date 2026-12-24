import assert from "node:assert/strict";
import { mkdirSync, writeFileSync } from "node:fs";
import { masterDeck } from "../../../packages/ooxml/examples/master-deck.ts";
import { images } from "../../../packages/ooxml/examples/sample-deck.ts";
import { exportPptx, importPptx, loadDocument, officeSdk } from "../../fixtures/office-sdk.ts";
import { clickEditorButton, pinSlideSidebar } from "../../playwright/editor-controls.ts";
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
  await clickEditorButton(page, "マスター編集");
  const edit = page.getByRole("dialog", { name: "マスター編集", exact: true });
  assert.equal(await page.locator("dialog[open]").count(), 1);
  for (const viewport of [
    { width: 1000, height: 720 },
    { width: 1600, height: 1000 },
  ]) {
    await page.setViewportSize(viewport);
    const bounds = await edit.evaluate((dialog) => {
      const host = dialog.querySelector(".ptica-editor")!.getBoundingClientRect();
      const bar = dialog.querySelector(".pg-master-toolbar")!.getBoundingClientRect();
      return { hostBottom: host.bottom, hostTop: host.top, barBottom: bar.bottom, overflow: dialog.scrollHeight > dialog.clientHeight };
    });
    assert.ok(bounds.hostTop >= bounds.barBottom && bounds.hostBottom <= viewport.height);
    assert.equal(bounds.overflow, false);
  }
  assert.equal(await edit.locator("header:visible").count(), 1, "ヘッダーを1つに集約する");
  assert.equal(await edit.locator('.pg-master-toolbar [aria-label="元に戻す"]').count(), 1);
  const parentBody = edit.locator('.pg-canvas [data-element-id="m.body"]');
  await parentBody.click({ position: { x: 8, y: 8 } });
  await edit.getByLabel("書式を編集する階層", { exact: true }).selectOption("2");
  const sizeField = edit.locator(".pg-inspector").getByLabel("文字の大きさ(pt)", { exact: true });
  await sizeField.fill("25");
  await sizeField.press("Tab");
  await page.screenshot({ path: "out/master-level-style.png" });
  await edit.getByRole("button", { name: "配色・フォント", exact: true }).click();
  await edit.getByLabel("アクセント 1", { exact: true }).fill("#123456");
  const font = edit.getByLabel("本文 日本語フォント", { exact: true });
  await edit.locator('[aria-label="本文 日本語フォント"][aria-busy="false"]').waitFor();
  const fontValue = await font.evaluate(
    (select) =>
      [...(select as HTMLSelectElement).options].find((o) => !o.disabled && o.value !== (select as HTMLSelectElement).value)!.value,
  );
  await font.selectOption(fontValue);
  await edit.getByRole("button", { name: "レイアウト: タイトルと画像", exact: true }).click();
  await edit.getByLabel("追加する入力枠の種類", { exact: true }).selectOption("body");
  await edit.getByRole("button", { name: "入力枠を追加", exact: true }).click();
  await edit.getByRole("button", { name: "マスター: 共通", exact: true }).click();
  const chooser = page.waitForEvent("filechooser");
  await edit.getByRole("button", { name: "画像を挿入", exact: true }).click();
  await (await chooser).setFiles({ name: "logo.png", mimeType: "image/png", buffer: Buffer.from(images.gradient!) });
  await edit.locator(".pg-canvas img").waitFor();
  await edit.getByRole("button", { name: "画像を挿入", exact: true }).focus();
  await page.keyboard.press("Control+z");
  await edit.locator(".pg-canvas img").waitFor({ state: "detached" });
  await page.keyboard.press("Control+Shift+z");
  await edit.locator(".pg-canvas img").waitFor();
  await edit.getByRole("button", { name: "レイアウト: タイトルと画像", exact: true }).click();
  await edit.locator(".pg-canvas [data-master-graphic] img").waitFor();
  await edit.getByRole("button", { name: "レイアウト: 未使用のレイアウト", exact: true }).click();
  await edit.locator('.pg-master-item[aria-pressed="true"]').click({ button: "right" });
  await edit.getByRole("menuitem", { name: "名前を変更", exact: true }).click();
  await edit.getByLabel("レイアウトの名前", { exact: true }).fill("本文用レイアウト");
  await edit.getByRole("button", { name: "名前を保存", exact: true }).click();
  await edit.getByRole("button", { name: "マスター: 共通", exact: true }).click();
  await edit.locator(".pg-canvas img").waitFor();
  mkdirSync("out", { recursive: true });
  await page.screenshot({ path: "out/master-editing.png" });
  await edit.getByRole("button", { name: "変更を保存して終了", exact: true }).click();
  await edit.waitFor({ state: "detached" });
  assert.equal(await page.locator("dialog[open]").count(), 0);
  const saved = await page.evaluate(() => window.playground.canvas.editor.deck);
  const styledBody = saved.masters![0]!.elements.find((el) => el.placeholder?.kind === "body")!;
  assert.ok(styledBody.type === "shape");
  assert.equal(styledBody.text!.paragraphs.find((p) => p.level === 2)!.endStyle.size, 2500);
  assert.equal(styledBody.text!.paragraphs[0]!.endStyle.size, 1800);
  assert.equal(saved.masters![0]!.theme!.colors.accent1, "123456");
  assert.equal(saved.masters![0]!.theme!.fonts.minor.eastAsian, fontValue);
  assert.equal(saved.theme.colors.accent1, masterDeck().theme.colors.accent1);
  assert.equal(saved.masterLayouts![1]!.name, "本文用レイアウト");
  await clickEditorButton(page, "マスター編集");
  await page.keyboard.press("Escape");
  assert.equal(await page.locator("dialog[open]").count(), 1);
  await edit.getByRole("button", { name: "変更を破棄して終了", exact: true }).click();
  assert.equal(await page.locator(".pg-canvas [data-master-graphic] img").count(), 1);
  await page.evaluate(() => {
    const ui = window.playground;
    ui.canvas.undo();
  });
  assert.equal(await page.locator(".pg-canvas [data-master-graphic] img").count(), 0);
  await page.evaluate(() => {
    const ui = window.playground;
    ui.canvas.redo();
    ui.canvas.selectSlide(1);
  });
  assert.equal(await page.locator(".pg-canvas [data-master-graphic] img").count(), 1);
  await page.locator('.pg-thumb[aria-current="true"]').click({ button: "right" });
  await page.getByRole("menuitem", { name: "このスライドからセクションを追加", exact: true }).click();
  const section = page.getByRole("dialog", { name: "セクションを追加", exact: true });
  await section.getByLabel("セクション名", { exact: true }).fill("本文");
  await section.getByRole("button", { name: "確定", exact: true }).click();
  await page.getByRole("button", { name: "折りたたむ: 本文", exact: true }).click();
  assert.equal(await page.locator(".pg-thumb[hidden]").count(), 1);
  await page.getByRole("button", { name: "展開: 本文", exact: true }).click();
  const picture = page.locator(".pg-canvas .cx-element").filter({ hasText: "ダブルクリックして画像を挿入" });
  const pictureChooser = page.waitForEvent("filechooser");
  await picture.dblclick({ position: { x: 10, y: 20 } });
  await (await pictureChooser).setFiles({ name: "photo.png", mimeType: "image/png", buffer: Buffer.from(images.gradient!) });
  await page.locator(".pg-canvas .cx-element:not([data-master-graphic]) img").waitFor();
  await page.locator('.pg-thumb[aria-pressed="true"]').click({ button: "right" });
  await page.getByRole("menuitem", { name: "レイアウトをリセット", exact: true }).click();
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
  await clickEditorButton(page, "マスター編集");
  await edit.locator(".pg-master-manage > summary").click();
  await edit.getByRole("button", { name: "標準マスターを追加", exact: true }).click();
  await edit.getByRole("button", { name: "レイアウト: 左右比較", exact: true }).click();
  await edit.locator('.pg-master-item[aria-pressed="true"]').click({ button: "right" });
  await edit.getByRole("menuitem", { name: "追加時の既定に設定", exact: true }).click();
  await edit.getByRole("button", { name: "変更を保存して終了", exact: true }).click();
  const configured = await page.evaluate(() => window.playground.canvas.editor.deck);
  const comparison = configured.masterLayouts!.find((l) => l.name === "左右比較")!;
  assert.deepEqual(configured.slides, result.deck.slides);
  assert.equal(configured.defaultMasterLayoutId, comparison.id);
  assert.equal(loadDocument(officeSdk.saveDocument(configured, media)).deck.defaultMasterLayoutId, comparison.id);
  await clickEditorButton(page, "レイアウトから追加");
  const add = page.getByRole("dialog", { name: "レイアウトから追加", exact: true });
  assert.equal(await add.locator("select").count(), 0);
  await page.screenshot({ path: "out/layout-picker.png" });
  await add.getByRole("button", { name: "閉じる", exact: true }).click();
  await clickEditorButton(page, "スライドを追加");
  await page.locator('.pg-thumb[aria-pressed="true"]').click({ button: "right" });
  await page.getByRole("menuitem", { name: "スライドを追加", exact: true }).click();
  const added = await page.evaluate(() => window.playground.canvas.editor.deck);
  assert.equal(added.slides.filter((s) => s.masterLayoutId === comparison.id).length, 2);
  assert.equal(added.slides.length, configured.slides.length + 2);
  await clickEditorButton(page, "レイアウトから追加");
  await page
    .getByRole("dialog", { name: "レイアウトから追加", exact: true })
    .getByRole("button", { name: "追加: 標準マスター / 画像と説明", exact: true })
    .click();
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
  await clickEditorButton(page, "マスター編集");
  await edit.locator(".pg-master-manage > summary").click();
  await edit.getByRole("button", { name: "別のファイルから取り込む", exact: true }).click();
  assert.equal(await page.locator("dialog[open]").count(), 1);
  const sourceChooser = page.waitForEvent("filechooser");
  await edit.getByRole("button", { name: "画像を含むPticaファイルを選ぶ", exact: true }).click();
  await (await sourceChooser).setFiles({ name: "source.ptica", mimeType: "application/zip", buffer: Buffer.from(bytes) });
  await edit.getByRole("checkbox", { name: "取り込む: 共通", exact: true }).check();
  await page.screenshot({ path: "out/master-import.png" });
  await edit.getByRole("button", { name: "選択したマスターを取り込む", exact: true }).click();
  await edit.locator(".pg-master-import").waitFor({ state: "detached" });
  await edit.locator(".pg-canvas img").waitFor();
  await edit.getByRole("button", { name: "変更を保存して終了", exact: true }).click();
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
  await clickEditorButton(page, "マスター編集");
  await edit.locator(`[data-source-id="${copied.deck.masters!.at(-1)!.id}"]`).click({ button: "right" });
  const masterMenu = edit.getByRole("menu", { name: "マスターの操作", exact: true });
  await masterMenu.waitFor();
  await page.screenshot({ path: "out/master-context-menu.png" });
  await masterMenu.getByRole("menuitem", { name: "マスターを削除（配下のレイアウトを含む）", exact: true }).click();
  await edit.getByRole("button", { name: "変更を保存して終了", exact: true }).click();
  const removed = await page.evaluate(() => window.playground.canvas.editor.deck);
  assert.deepEqual(removed.masters, explicit.masters);
  assert.deepEqual(removed.masterLayouts, explicit.masterLayouts);
  assert.equal(removed.defaultMasterLayoutId, explicit.defaultMasterLayoutId);
  await page.evaluate(() => window.playground.canvas.undo());
  assert.deepEqual(await page.evaluate(() => window.playground.canvas.editor.deck), copied.deck);
  await page.getByRole("button", { name: "テキストを挿入", exact: true }).click();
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
