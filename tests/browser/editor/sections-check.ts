import assert from "node:assert/strict";
import { mkdirSync, writeFileSync } from "node:fs";
import { loadDocument, saveDocument } from "../../../packages/extension-office/src/document.ts";
import { addSlide, createDeck, Editor } from "../../../packages/extension-office/src/model.ts";
import { exportPptx, importPptx } from "../../../packages/extension-office/src/pptx.ts";
import { pinSlideSidebar } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1440, height: 1000 } });

test("sections-check", async ({ context }) => {
  const url = serverURL("playground");

  const page = await context.newPage();
  page.setDefaultTimeout(10000);
  const errors: string[] = [];
  page.on("pageerror", (e) => errors.push(e.message));
  const editor = new Editor(createDeck());
  for (let i = 0; i < 6; i++) editor.transact({ operations: addSlide(editor.deck, `s${i}`, undefined, "standard.layout6") });
  await page.goto(url);
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), editor.deck);
  await pinSlideSidebar(page);
  const state = () => page.evaluate(() => window.playground.canvas.editor.deck);
  const add = async (id: string, name: string) => {
    await page.locator(`.pg-thumb[data-slide-id="${id}"]`).click({ button: "right" });
    await page.getByRole("menuitem", { name: "このスライドからセクションを追加", exact: true }).click();
    const dialog = page.getByRole("dialog", { name: "セクションを追加", exact: true });
    await dialog.getByLabel("セクション名", { exact: true }).fill(name);
    await dialog.getByRole("button", { name: "確定", exact: true }).click();
  };
  await add("s2", "本文");
  await add("s4", "まとめ");
  const before = await state();
  assert.equal(before.sections!.length, 3);
  await page.getByRole("button", { name: "セクション: 本文", exact: true }).click();
  assert.equal(await page.locator('.pg-thumb[aria-pressed="true"]').count(), 2);
  await page.getByRole("button", { name: "折りたたむ: 本文", exact: true }).click();
  assert.equal(await page.locator(".pg-thumb[hidden]").count(), 2);
  await page
    .getByRole("button", { name: "セクション: 本文", exact: true })
    .dragTo(page.locator(".pg-section-header").first(), { targetPosition: { x: 20, y: 1 } });
  const moved = await state();
  assert.deepEqual(
    moved.slides.map((s) => s.id),
    ["s2", "s3", "s0", "s1", "s4", "s5"],
  );
  assert.equal(moved.sections![0]!.name, "本文");
  assert.equal(await page.locator(".pg-thumb[hidden]").count(), 2);
  mkdirSync("out", { recursive: true });
  await page.screenshot({ path: "out/sections.png" });
  const bytes = saveDocument(moved, {});
  assert.deepEqual(loadDocument(bytes).deck, moved);
  const pptx = exportPptx(moved);
  const imported = importPptx(pptx.data);
  assert.deepEqual(
    imported.deck.sections!.map((s) => [s.name, s.slideIds.length]),
    [
      ["本文", 2],
      ["既定のセクション", 2],
      ["まとめ", 2],
    ],
  );
  writeFileSync("out/sections.ptica", bytes);
  writeFileSync("out/sections.pptx", pptx.data);
  await page.evaluate(() => window.playground.canvas.undo());
  assert.deepEqual(await state(), before);
  await page.getByRole("button", { name: "セクション: 本文", exact: true }).click({ button: "right" });
  await page.getByRole("menuitem", { name: "セクションを解除（スライドは残す）", exact: true }).click();
  assert.equal((await state()).slides.length, 6);
  assert.equal((await state()).sections!.length, 2);
  await page.evaluate(() => window.playground.canvas.undo());
  await page.getByRole("button", { name: "セクション: 本文", exact: true }).click({ button: "right" });
  await page.getByRole("menuitem", { name: "セクションとスライドを削除", exact: true }).click();
  assert.deepEqual(
    (await state()).slides.map((s) => s.id),
    ["s0", "s1", "s4", "s5"],
  );
  await page.evaluate(() => window.playground.canvas.undo());
  assert.deepEqual(await state(), before);
  assert.deepEqual(errors, []);
  console.log("セクション: 右クリック追加・一括選択・折りたたみ・ドラッグ移動・解除/削除・Undo・保存・PPTX往復が成功");
});
