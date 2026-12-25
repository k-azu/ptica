import assert from "node:assert/strict";
import { mkdirSync, writeFileSync } from "node:fs";
import { addSlide, createDeck, Editor } from "@ptica/extension-office/model";
import { exportPptx, importPptx, loadDocument, officeSdk } from "../../fixtures/office-sdk.ts";

import { pinSlideSidebar, startSection } from "../../playwright/editor-controls.ts";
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
  const undo = () => page.evaluate(() => window.playground.canvas.undo());
  const thumb = (id: string) => page.locator(`.pg-thumb[data-slide-id="${id}"]`);
  const heading = (name: string) => page.locator(".pg-section-title").filter({ hasText: name });
  const item = (name: string) => page.getByRole("menuitem", { name, exact: true });
  await startSection(page, thumb("s2"), "本文");
  await startSection(page, thumb("s4"), "まとめ");
  const before = await state();
  assert.deepEqual(
    before.sections!.map((section) => section.name),
    ["既定のセクション", "本文", "まとめ"],
  );
  await heading("本文").click();
  assert.equal(await page.locator(".pg-thumb[hidden]").count(), 2);
  await heading("本文").dragTo(page.locator(".pg-section-header").first(), { targetPosition: { x: 20, y: 1 } });
  const moved = await state();
  assert.deepEqual(
    moved.slides.map((s) => s.id),
    ["s2", "s3", "s0", "s1", "s4", "s5"],
  );
  assert.equal(moved.sections![0]!.name, "本文");
  assert.equal(await page.locator(".pg-thumb[hidden]").count(), 2);
  mkdirSync("out", { recursive: true });
  await page.screenshot({ path: "out/sections.png" });
  const bytes = officeSdk.saveDocument(moved, {});
  assert.deepEqual(loadDocument(bytes).deck, moved);
  const pptx = await exportPptx(moved);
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
  await undo();
  assert.deepEqual(await state(), before);
  await heading("本文").click({ button: "right" });
  await item("セクションを解除（スライドは残す）").click();
  assert.equal((await state()).slides.length, 6);
  assert.equal((await state()).sections!.length, 2);
  await undo();
  await heading("本文").click({ button: "right" });
  await item("セクションとスライド2枚を削除").click();
  assert.deepEqual(
    (await state()).slides.map((s) => s.id),
    ["s0", "s1", "s4", "s5"],
  );
  await page.locator(".pg-notice").getByRole("button", { name: "元に戻す" }).click();
  assert.deepEqual(await state(), before);
  assert.equal(await page.locator(".pg-notice").count(), 0);
  assert.deepEqual(errors, []);
});

test("a double click renames a section also where folding shortens the list", async ({ page }) => {
  const editor = new Editor(createDeck());
  for (let i = 0; i < 9; i++) editor.transact({ operations: addSlide(editor.deck, `s${i}`, undefined, "standard.layout6") });
  const ids = editor.deck.slides.map((slide) => slide.id);
  const deck = {
    ...editor.deck,
    sections: [
      { id: "first", name: "前半", slideIds: ids.slice(0, 5) },
      { id: "last", name: "後半", slideIds: ids.slice(5) },
    ],
  };
  await page.goto(serverURL("playground"));
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  await pinSlideSidebar(page);
  const list = page.locator(".pg-slides");
  const scrollTop = () => list.evaluate((node) => node.scrollTop);
  await list.evaluate((node) => node.scrollTo(0, node.scrollHeight));
  const name = page.locator(".pg-section-name").filter({ hasText: "後半" });
  await name.dblclick();
  const field = page.getByRole("textbox", { name: "セクション名", exact: true });
  // Both presses fold and unfold the section, so it is open as before.
  assert.equal(await page.locator(".pg-thumb[hidden]").count(), 0);
  await field.fill("まとめ");
  await page.keyboard.press("Enter");
  assert.equal(await page.evaluate(() => window.playground.canvas.editor.deck.sections![1]!.name), "まとめ");

  // A single press leaves the heading under the pointer, and the list closes the gap when the pointer goes.
  await list.evaluate((node) => node.scrollTo(0, node.scrollHeight));
  const heading = page.locator(".pg-section-title").filter({ hasText: "まとめ" });
  const at = (await heading.boundingBox())!;
  await heading.click();
  assert.equal(await page.locator(".pg-thumb[hidden]").count(), 4);
  assert.ok(Math.abs((await heading.boundingBox())!.y - at.y) <= 1);
  const held = await scrollTop();
  await page.locator(".pg-workspace").hover();
  await page.waitForFunction((top) => document.querySelector(".pg-slides")!.scrollTop < top, held);
});
