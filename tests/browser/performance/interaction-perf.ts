import assert from "node:assert/strict";
import {
  createEmptyDeck,
  createFrame,
  createShape,
  createSlide,
  createTable,
  points,
} from "../../../packages/extension-office/src/model.ts";
import { checkArgs, serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1600, height: 1000 } });

test("interaction-perf", async ({ context }) => {
  const url = serverURL("playground");

  const page = await context.newPage();
  await page.goto(url);
  for (const count of [2, 40]) {
    const deck = createEmptyDeck();
    for (let i = 0; i < count; i++)
      deck.slides.push(
        createSlide(`s${i}`, [
          createShape(`shape${i}`, "roundRect", createFrame(points(60), points(50), points(100), points(60))),
          createTable(`table${i}`, createFrame(points(60), points(150), points(560), points(320)), 8, 10),
        ]),
      );
    await page.evaluate((deck) => {
      const ui = window.playground;
      ui.replaceDocument(deck, {});
      ui.canvas.select(["table0"]);
    }, deck);
    for (const id of ["shape0", "table0"]) {
      await page.evaluate((id) => window.playground.canvas.select([id]), id);
      const watch = await page.evaluateHandle((id) => {
        const node = document.querySelector<HTMLElement>(`.pg-canvas .cx-element[data-element-id="${id}"]`)!;
        const samples: number[] = [];
        let start = 0;
        const begin = () => {
          start = performance.now();
        };
        const end = () => {
          document.querySelector(".pg-canvas")!.getBoundingClientRect();
          samples.push(performance.now() - start);
        };
        window.addEventListener("pointermove", begin, true);
        window.addEventListener("pointermove", end);
        return { node, samples, begin, end };
      }, id);
      const target =
        id === "table0" ? page.locator('[data-table-edge="top"]') : page.locator(`.pg-canvas .cx-element[data-element-id="${id}"]`);
      const box = (await target.boundingBox())!;
      const x = box.x + box.width / (id === "table0" ? 4 : 2),
        y = box.y + box.height / 2;
      await page.mouse.move(x, y);
      await page.mouse.down();
      for (let n = 1; n <= 20; n++) await page.mouse.move(x + n * 3, y + n);
      await page.mouse.up();
      const result = await watch.evaluate(({ node, samples, begin, end }) => {
        window.removeEventListener("pointermove", begin, true);
        window.removeEventListener("pointermove", end);
        const ui = window.playground;
        const after = ui.canvas.editor.deck;
        const start = performance.now();
        ui.canvas.undo();
        document.querySelector(".pg-canvas")!.getBoundingClientRect();
        const undo = performance.now() - start;
        const redoStart = performance.now();
        ui.canvas.redo();
        document.querySelector(".pg-canvas")!.getBoundingClientRect();
        return {
          drag: samples.slice(2).sort((a, b) => a - b)[Math.floor((samples.length - 2) / 2)],
          undo,
          redo: performance.now() - redoStart,
          reused: node === document.querySelector(`.pg-canvas .cx-element[data-element-id="${node.dataset.elementId}"]`),
          restored: JSON.stringify(after) === JSON.stringify(ui.canvas.editor.deck),
        };
      });
      console.log(`${count}枚 ${id}: ${JSON.stringify(result)}`);
      assert.ok(result.restored, "Undo/Redoで確定後の文書へ戻る");
      if (checkArgs().includes("--assert")) {
        assert.ok(result.reused, "位置変更では本文・表のDOMを保持する");
        assert.ok(result.drag! < 16.7, "ドラッグのイベント処理と同期レイアウトの中央値が16.7ms以内");
      }
    }
  }
});
