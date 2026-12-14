import assert from "node:assert/strict";
import { mkdirSync } from "node:fs";
import { PNG } from "pngjs";
import type { ShapeElement } from "../../../packages/extension-office/src/model.ts";
import { measurementFonts, serverURL, test } from "../../playwright/fixtures.ts";

test.use({
  viewport: { width: 1500, height: 1000 },
  launchOptions: measurementFonts,
});

test("selection-check", async ({ context }) => {
  // 句読点を含む選択の背景と文字を実際の画素で検査する。DOM上の選択位置だけでは文字消失を検出できない。

  const url = serverURL("playground");

  const page = await context.newPage();
  page.setDefaultTimeout(15000);
  await page.goto(url);
  await page.addStyleTag({ content: ".pg-canvas ::selection { background: #00ff00; color: #ff00ff; }" });
  mkdirSync("out/selection-check", { recursive: true });
  for (const width of [10000000, 1905000])
    for (const align of ["left", "center", "right", "justify"] as const) {
      await page.evaluate(
        ({ align, width }) => {
          const pg = window.playground;
          pg.canvas.exitMode("text");
          const shape = pg.canvas.editor.deck.slides[0]!.elements.find((el) => el.id === "title") as ShapeElement;
          const text = structuredClone(shape.text!);
          const paragraph = text.paragraphs[0]!;
          paragraph.align = align;
          paragraph.endStyle.size = 3600;
          paragraph.inlines = [{ type: "text", text: "前、後。次、終。", style: { ...paragraph.endStyle, size: 3600 } }];
          text.paragraphs = [paragraph];
          const result = pg.canvas.editor.transact({
            operations: [
              { type: "setElementProps", elementId: "title", props: { text, frame: { ...shape.frame, cx: width, cy: 1905000 } } },
            ],
          });
          if (!result.ok) throw new Error(JSON.stringify(result.errors));
          pg.canvas.startEditing("title");
          pg.canvas.text.setSelection(width === 1905000 ? 8 : 0, width === 1905000 ? 0 : 8);
        },
        { align, width },
      );
      const rects = await page.evaluate(() =>
        [...document.querySelectorAll<HTMLElement>('.pg-canvas [contenteditable="true"] [data-hang-mark]')].map((mark) => {
          const rect = mark.getBoundingClientRect();
          const style = getComputedStyle(mark);
          const canvas = document.createElement("canvas");
          const context = canvas.getContext("2d")!;
          context.font = `${style.fontWeight} ${style.fontSize} ${style.fontFamily}`;
          return { x: rect.x, y: rect.y, width: context.measureText(mark.textContent!).width, height: rect.height };
        }),
      );
      assert.equal(rects.length, 4);
      const pixels = PNG.sync.read(await page.screenshot({ path: `out/selection-check/${align}-${width}.png` }));
      for (const [i, rect] of rects.entries()) {
        let background = 0,
          ink = 0;
        for (let y = Math.max(0, Math.ceil(rect.y)); y < Math.min(pixels.height, Math.floor(rect.y + rect.height)); y++)
          for (let x = Math.max(0, Math.ceil(rect.x)); x < Math.min(pixels.width, Math.floor(rect.x + rect.width)); x++) {
            const pos = (y * pixels.width + x) * 4;
            const [r, g, b] = pixels.data.subarray(pos, pos + 3);
            if (g! > 200 && r! < 50 && b! < 50) background++;
            if (r! > 150 && b! > 150 && g! < 100) ink++;
          }
        assert.ok(background > rect.width * rect.height * 0.3, `${align} の句読点${i + 1}の位置に選択背景がある: ${background}`);
        assert.ok(ink > 5, `${align} の句読点${i + 1}が選択中も表示される: ${ink}`);
      }
      await page.keyboard.insertText("置換");
      const replaced = await page.evaluate(() => {
        const pg = window.playground;
        const shape = pg.canvas.editor.deck.slides[0]!.elements.find((el) => el.id === "title") as ShapeElement;
        return shape.text!.paragraphs[0]!.inlines.map((i) => (i.type === "text" ? i.text : "")).join("");
      });
      assert.equal(replaced, "置換");
    }
  console.log("文字選択: 左・中央・右・両端揃え × 通常幅/折り返し幅で句読点の選択背景と文字の表示、範囲置換が合格");
});
