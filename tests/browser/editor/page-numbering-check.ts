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
  pageNumberElement,
  points,
} from "@ptica/extension-office/model";
import { timeBudget } from "../../../tools/timing-budget.ts";
import { exportPptx, loadDocument, officeSdk } from "../../fixtures/office-sdk.ts";
import { pinSlideSidebar } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1440, height: 1000 } });

test("page-numbering-check", async ({ context }) => {
  const deck = createEmptyDeck();
  deck.slides = Array.from({ length: 40 }, (_, i) =>
    createSlide(`s${i}`, [
      createTextBox(
        `text${i}`,
        createFrame(points(40), points(40), points(400), points(60)),
        createTextBody([createParagraph([createTextRun(`本文 ${i + 1}`)])], { autofit: { kind: "resizeShape" } }),
      ),
    ]),
  );
  const url = serverURL("playground");

  const page = await context.newPage();
  await page.goto(url);
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  await pinSlideSidebar(page);
  const openSettings = async (at: string) => {
    await page.locator(at).first().click({ button: "right" });
    await page.getByRole("menuitem", { name: "ページ番号", exact: true }).click();
  };
  await openSettings(".pg-thumb");
  // The settings are in the panel beside the slide, where the number on it stays in view.
  const field = (label: string) => page.getByLabel(label, { exact: true });
  const slideNumber = page.locator('.pg-properties [data-scope="slide"]').getByRole("checkbox", { name: "ページ番号", exact: true });
  assert.equal(await page.getByRole("dialog").count(), 0, "モーダルで隠さない");
  const scope = (name: "document" | "slide") => page.locator(`.pg-scope-bar button[data-scope="${name}"]`).click();
  // 文書で番号を使っていない間は、スライドの範囲に欄を出さず、文書の設定へ移るボタンを置く。
  await scope("slide");
  assert.equal(await slideNumber.count(), 0, "文書の番号が無効な間はスライドの欄を出さない");
  await page.getByRole("button", { name: "ページ番号を設定", exact: true }).click();
  await page.getByRole("button", { name: "表紙の番号を隠し、2枚目を1にする", exact: true }).click();
  assert.equal(await field("1枚目の番号").inputValue(), "0");
  assert.match((await page.locator('[data-section="page-numbering"]').textContent())!, /1枚目: なし \/ 2枚目: 1/);
  await scope("slide");
  assert.equal(await slideNumber.isChecked(), false);
  await slideNumber.check();
  assert.equal(await page.locator('.pg-canvas [data-element-id*="page-number"]').count(), 1);
  await scope("document");
  await field("ページ番号を付ける").uncheck();
  assert.equal(await page.locator('.pg-canvas [data-element-id*="page-number"]').count(), 0);
  await field("ページ番号を付ける").check();
  assert.equal(await page.locator('.pg-canvas [data-element-id*="page-number"]').count(), 1);
  await field("1枚目の番号").fill("5");
  await field("1枚目の番号").press("Tab");
  assert.match((await page.locator('.pg-canvas [data-element-id*="page-number"]').textContent())!, /5/);
  await page.getByRole("button", { name: "表紙の番号を隠し、2枚目を1にする", exact: true }).click();
  assert.equal(await page.getByRole("button", { name: "表紙の番号を隠し、2枚目を1にする", exact: true }).count(), 0);
  await page.screenshot({ path: "out/page-numbering-settings.png", fullPage: true });
  const result = await page.evaluate(async () => {
    const ui = window.playground;
    ui.canvas.selectSlide(1);
    ui.canvas.select(["text1"]);
    const canvas = document.querySelector(".pg-canvas") ?? document;
    const textNode = canvas.querySelector('[data-element-id="text1"]');
    const times = [];
    for (let i = 0; i < 10; i++) {
      const t = performance.now();
      const r = ui.canvas.editor.transact({ operations: [{ type: "moveSlide", slideId: "s1", index: i % 2 ? 1 : 39 }] });
      if (!r.ok) throw new Error(JSON.stringify(r));
      document.querySelector(".cx-slide")!.getBoundingClientRect();
      times.push(performance.now() - t);
      await new Promise<void>((resolve) => requestAnimationFrame(() => setTimeout(resolve, 0)));
    }
    const slot = ui.canvas.editor.deck.slides[1]!.elements.find((e) => e.type === "shape" && e.pageNumber)!;
    ui.canvas.startEditing(slot.id);
    const protectedText = ui.canvas.state.mode.kind !== "text";
    const sameDom = textNode === canvas.querySelector('[data-element-id="text1"]');
    ui.canvas.select([slot.id]);
    ui.canvas.undo();
    ui.canvas.redo();
    return { times, sameDom, protectedText, deck: ui.canvas.editor.deck };
  });
  assert.equal(result.sameDom, true, "並べ替えで本文のDOMを交換しない");
  assert.equal(result.protectedText, true, "番号の直接入力を開始しない");
  const median = result.times.sort((a, b) => a - b)[5]!;
  timeBudget("40枚の番号更新と表示（中央値）", median, 50);
  assert.equal(pageNumberElement(result.deck.slides[1]!)!.text!.paragraphs[0]!.inlines[0]!.type, "text");
  const bytes = officeSdk.saveDocument(result.deck, {});
  assert.deepEqual(loadDocument(bytes).deck, result.deck);
  mkdirSync("out", { recursive: true });
  writeFileSync("out/page-numbering.ptica", bytes);
  writeFileSync("out/page-numbering.pptx", (await exportPptx(result.deck)).data);
  await page.screenshot({ path: "out/page-numbering.png", fullPage: true });
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), createEmptyDeck());
  await pinSlideSidebar(page);
  await openSettings(".pg-slides");
  assert.equal(await page.getByRole("button", { name: "表紙の番号を隠し、2枚目を1にする", exact: true }).count(), 0);
  assert.equal(await slideNumber.count(), 0);
  console.log(JSON.stringify({ slides: 40, medianMs: median, sameDom: result.sameDom, protectedText: result.protectedText, saved: true }));
});
