import assert from "node:assert/strict";
import type { TableElement } from "../../../packages/extension-office/src/model.ts";
import { panelField, setEditorProperty } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1700, height: 1200 } });

test("format-check", async ({ context }) => {
  const url = serverURL("playground");

  const page = await context.newPage();
  page.setDefaultTimeout(15000);
  await page.goto(url);
  await page.getByRole("button", { name: "表を挿入", exact: true }).click();
  const table = () =>
    page.evaluate(() => {
      const pg = window.playground;
      return pg.canvas.editor.deck.slides[pg.canvas.state.slideIndex]!.elements.find(
        (e) => e.id === pg.canvas.state.selection[0],
      ) as TableElement;
    });
  let t = await table();
  const fontSelect = page.getByLabel("日本語フォント", { exact: true });
  await fontSelect.locator('option[value="メイリオ"]').waitFor({ state: "attached" });
  const family = await fontSelect.evaluate((node) => {
    const options = [...(node as HTMLSelectElement).options];
    return (
      options.find((option) => option.value === "メイリオ" && !option.disabled)?.value ??
      options.find((option) => option.parentElement?.getAttribute("label") === "利用可能")?.value
    );
  });
  assert.ok(family, "検証環境に利用可能なフォントが必要");
  await setEditorProperty(page, "日本語フォント", family);
  await setEditorProperty(page, "文字サイズ(pt)", "24");
  await (await panelField(page, "太字")).check();
  t = await table();
  assert.equal(t.cells[0]!.text.paragraphs[0]!.endStyle.size, 2400);
  assert.equal(t.cells[0]!.text.paragraphs[0]!.endStyle.fonts.eastAsian.value, family);
  assert.equal(t.cells[1]!.text.paragraphs[0]!.endStyle.size, 1800);
  // 端末のフォントの取得は本体の画面に置かない。選択欄は対応フォントの一覧から選ぶ。
  assert.equal(await page.getByRole("button", { name: "端末のフォント一覧を取得", exact: true, includeHidden: true }).count(), 0);
  const noto = (await panelField(page, "日本語フォント")).locator('option[value="Noto Sans JP"]');
  if (await noto.evaluate((node) => !(node as HTMLOptionElement).disabled)) {
    await setEditorProperty(page, "日本語フォント", "Noto Sans JP");
    assert.equal((await table()).cells[0]!.text.paragraphs[0]!.endStyle.fonts.eastAsian.value, "Noto Sans JP");
    await page.getByRole("button", { name: "元に戻す", exact: true }).click();
    assert.equal((await table()).cells[0]!.text.paragraphs[0]!.endStyle.fonts.eastAsian.value, family);
  }
  const cell = page.locator(`.pg-canvas [data-cell-id="${t.cells[0]!.id}"]`);
  await cell.dblclick();
  await page.keyboard.insertText("甲乙丙");
  await page.evaluate(() => window.playground.canvas.text.setSelection(1, 2));
  await setEditorProperty(page, "文字サイズ(pt)", "32");
  t = await table();
  assert.deepEqual(
    t.cells[0]!.text.paragraphs[0]!.inlines.map((i) => i.style.size),
    [2400, 3200, 2400],
  );
  await page.keyboard.press("Control+z");
  assert.equal((await table()).cells[0]!.text.paragraphs[0]!.inlines[0]!.style.size, 2400);
  await page.evaluate(() => window.playground.canvas.text.setSelection(3, 3));
  const beforeInvalid = await table();
  await setEditorProperty(page, "文字サイズ(pt)", "0");
  await page.locator(".pg-properties").getByRole("radio", { name: "中央揃え", exact: true }).click();
  assert.equal(
    (await table()).cells[0]!.text.paragraphs[0]!.endStyle.size,
    beforeInvalid.cells[0]!.text.paragraphs[0]!.endStyle.size,
    "不正な文字サイズは適用しない",
  );
  assert.equal((await table()).cells[0]!.text.paragraphs[0]!.align, "center", "別の有効な項目は自動適用する");
  await setEditorProperty(page, "文字サイズ(pt)", "24");
  await page.locator(".pg-properties").getByRole("radio", { name: "左揃え", exact: true }).click();
  await page.evaluate(() => {
    const pg = window.playground;
    pg.canvas.startEditing(pg.canvas.state.selection[0]!, {
      cellId: (
        pg.canvas.editor.deck.slides[pg.canvas.state.slideIndex]!.elements.find(
          (e) => e.id === pg.canvas.state.selection[0],
        ) as TableElement
      ).cells[0]!.id,
    });
    pg.canvas.text.setSelection(3, 3);
  });
  await page.keyboard.press("Control+i");
  await page.keyboard.press("Shift+Enter");
  await page.keyboard.insertText("追加");
  assert.equal((await table()).cells[0]!.text.paragraphs[0]!.inlines.at(-1)!.style.italic, true);
  await page.keyboard.press("Escape");
  const before = JSON.stringify(await table());
  await setEditorProperty(page, "行間", "150");
  await page.locator(".pg-properties").getByRole("radio", { name: "番号の箇条書き", exact: true }).click();
  assert.equal((await table()).cells[0]!.text.paragraphs[0]!.lineSpacing.value, 150000);
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.equal((await table()).cells[0]!.text.paragraphs[0]!.lineSpacing.value, 150000);
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.equal(JSON.stringify(await table()), before);
  console.log("共通書式: 空セル・文字選択・フォント・カーソル書式・段落・Undoが合格");
});
