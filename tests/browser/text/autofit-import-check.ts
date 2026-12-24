import assert from "node:assert/strict";
import { mkdirSync, writeFileSync } from "node:fs";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type ShapeElement,
} from "@ptica/extension-office/model";
import { strToU8, zipSync } from "fflate";
import { exportPptx, exportPptxParts, importPptx } from "../../fixtures/office-sdk.ts";
import { setEditorProperty } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1500, height: 1000 } });
test("autofit-import-check", async ({ page }) => {
  const deck = createEmptyDeck();
  const body = () =>
    createTextBody([
      createParagraph([createTextRun("原本の本文", { size: 2400 })], {
        lineSpacing: { kind: "percent", value: 150000 },
      }),
    ]);
  deck.slides.push(
    createSlide("s", [
      createTextBox("grow", createFrame(200000, 200000, 2000000, 1000000), body()),
      createTextBox("shrink", createFrame(4000000, 200000, 2000000, 1000000), body()),
    ]),
  );
  const parts = (await exportPptxParts(deck)).data;
  let index = 0;
  parts.set(
    "ppt/slides/slide1.xml",
    String(parts.get("ppt/slides/slide1.xml")).replace(
      /<\/a:bodyPr>/g,
      () => `${index++ === 0 ? "<a:spAutoFit/>" : '<a:normAutofit fontScale="75000" lnSpcReduction="20000"/>'}</a:bodyPr>`,
    ),
  );
  const source = importPptx(zipSync(Object.fromEntries([...parts].map(([k, v]) => [k, typeof v === "string" ? strToU8(v) : v]))));
  assert.deepEqual(source.diagnostics, []);
  const [grow, shrink] = source.deck.slides[0]!.elements as ShapeElement[];
  const errors: string[] = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.goto(serverURL("playground"));
  await page.waitForFunction(() => !!window.playground);
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), source.deck);
  await page.evaluate(() => document.fonts.ready);
  const state = () => page.evaluate(() => window.playground.canvas.editor.deck);
  assert.deepEqual(await state(), source.deck, "取込時には原本の自動調整率と枠を保つ");
  const before = await state();
  await page.evaluate((id) => window.playground.canvas.startEditing(id), grow!.id);
  await page.keyboard.insertText("追加した長い文章が枠の高さに反映されます。".repeat(4));
  await page.keyboard.press("Escape");
  const grown = (await state()).slides[0]!.elements[0] as ShapeElement;
  assert.ok(grown.frame.cy > grow!.frame.cy);
  assert.equal(grown.text!.paragraphs[0]!.inlines[0]!.style.size, 2400);
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.deepEqual(await state(), before);
  await page.evaluate((id) => window.playground.canvas.startEditing(id), shrink!.id);
  await page.keyboard.insertText("追加した文章は枠に合わせて縮小します。".repeat(4));
  await page.keyboard.press("Escape");
  const edited = await state(),
    changed = edited.slides[0]!.elements[1] as ShapeElement;
  assert.deepEqual(changed.frame, shrink!.frame);
  assert.ok(changed.text!.autofit.kind === "shrinkText" && changed.text!.autofit.fontScale! < 75000);
  assert.equal(changed.text!.autofit.lineSpacingReduction, 20000);
  assert.equal(changed.text!.paragraphs[0]!.lineSpacing.value, 150000);
  assert.equal(changed.text!.paragraphs[0]!.inlines[0]!.style.size, 2400);
  await page.evaluate((id) => window.playground.canvas.select([id]), shrink!.id);
  // The panel has no field for how much the lines come closer, and keeps it when another setting of the box changes.
  await setEditorProperty(page, "横の余白(cm)", "0.2");
  const reconfigured = (await state()).slides[0]!.elements[1] as ShapeElement;
  assert.ok(reconfigured.text!.autofit.kind === "shrinkText");
  assert.equal(reconfigured.text!.autofit.lineSpacingReduction, 20000);
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.deepEqual(await state(), edited);
  await page.evaluate(async () => {
    const ui = window.playground;
    await ui.open(ui.save());
  });
  assert.deepEqual(await state(), edited);
  const exported = await exportPptx(edited),
    back = importPptx(exported.data);
  assert.deepEqual(exported.diagnostics, []);
  assert.deepEqual(back.diagnostics, []);
  assert.deepEqual((back.deck.slides[0]!.elements[1] as ShapeElement).text, changed.text);
  mkdirSync("out", { recursive: true });
  writeFileSync("out/autofit-import.pptx", exported.data);
  assert.deepEqual(errors, []);
});
