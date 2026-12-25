import assert from "node:assert/strict";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  points,
} from "@ptica/extension-office/model";
import { checkArgs, serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1440, height: 960 } });

test("slide-move-check", async ({ context }) => {
  // 同じ環境で変更前後を比較する。--assert は操作数・DOM再利用・内容保持も検証する。
  const verify = checkArgs().includes("--assert");
  const url = serverURL("playground");

  const page = await context.newPage();
  await page.goto(url);
  for (const count of [2, 40]) {
    const deck = createEmptyDeck();
    for (let i = 0; i < count; i++) {
      const text = createTextBox(
        `text${i}`,
        createFrame(points(40), points(40), points(400), points(60)),
        createTextBody([createParagraph([createTextRun("並べ替えても本文と表の寸法を保持する")])], { autofit: { kind: "resizeShape" } }),
      );
      deck.slides.push(
        createSlide(`s${i}`, [text, createTable(`table${i}`, createFrame(points(40), points(160), points(500), points(200)), 4, 4)]),
      );
    }
    await page.evaluate((deck) => {
      const ui = window.playground;
      ui.replaceDocument(deck, {});
      ui.canvas.select(["text0"]);
    }, deck);
    const results = await page.evaluate(async () => {
      const ui = window.playground;
      const results = [];
      const original = ui.canvas.editor.deck.slides;
      for (let i = 0; i < 10; i++) {
        const thumb = document.querySelector<HTMLElement>('.pg-thumb[data-slide-id="s0"]')!;
        thumb.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true }));
        const choice = (label: string) =>
          [...document.querySelectorAll<HTMLButtonElement>('[role="menuitem"]')].find((el) => el.firstChild!.textContent === label)!;
        choice("並べ替え").click();
        const item = choice(i % 2 ? "先頭へ" : "末尾へ");
        const field = document.querySelector('[aria-label="テキストの自動調整"]');
        let operations = 0;
        const off = ui.canvas.editor.subscribe((event) => {
          operations = event.operations.length;
        });
        const start = performance.now();
        item.click();
        const js = performance.now() - start;
        document.querySelector(".pg-slides")!.getBoundingClientRect();
        const layout = performance.now() - start;
        off();
        results.push({
          js,
          layout,
          operations,
          reused: field !== null && field === document.querySelector('[aria-label="テキストの自動調整"]'),
          active: ui.canvas.editor.deck.slides[ui.canvas.state.slideIndex]?.id,
          unchanged: original.every((s) => ui.canvas.editor.deck.slides.find((next) => next.id === s.id) === s),
        });
        await new Promise<void>((resolve) => requestAnimationFrame(() => setTimeout(resolve, 0)));
      }
      return results;
    });
    const median = (key: "js" | "layout") => results.map((r) => r[key]).sort((a, b) => a - b)[results.length >> 1]!;
    console.log(
      JSON.stringify({
        slides: count,
        jsMs: median("js"),
        layoutMs: median("layout"),
        operations: results.map((r) => r.operations),
        reused: results.every((r) => r.reused),
        unchanged: results.every((r) => r.unchanged),
      }),
    );
    if (verify)
      for (const result of results) {
        assert.equal(result.operations, 1);
        assert.equal(result.reused, true, "並べ替えで書式欄を再構築しない");
        assert.equal(result.unchanged, true, "並べ替えで内容や寸法を変更しない");
        assert.equal(result.active, "s0");
      }
    if (verify) assert.ok(median("layout") < 50, "並べ替えの処理と配置は50ms以内");
    const changes = await page.evaluate(async () => {
      const ui = window.playground;
      const original = ui.canvas.editor.deck.slides;
      const results = [];
      for (let i = 0; i < 6; i++) {
        ui.canvas.selectSlide(0);
        for (const label of ["スライドを追加", "削除"]) {
          const id = ui.canvas.editor.deck.slides[ui.canvas.state.slideIndex]!.id;
          document
            .querySelector<HTMLElement>(`.pg-thumb[data-slide-id="${id}"]`)!
            .dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true }));
          const item = [...document.querySelectorAll<HTMLButtonElement>('[role="menuitem"]')].find(
            (el) => el.firstChild!.textContent === label,
          )!;
          let renders = 0,
            operations = 0;
          const off = ui.canvas.subscribe(() => renders++);
          const offEditor = ui.canvas.editor.subscribe((event) => {
            operations = event.operations.length;
          });
          const start = performance.now();
          item.click();
          const js = performance.now() - start;
          document.querySelector(".pg-canvas")!.getBoundingClientRect();
          const layout = performance.now() - start;
          off();
          offEditor();
          results.push({
            label,
            js,
            layout,
            renders,
            operations,
            unchanged: original.every((slide) => ui.canvas.editor.deck.slides.find((s) => s.id === slide.id) === slide),
          });
          await new Promise<void>((resolve) => requestAnimationFrame(() => setTimeout(resolve, 0)));
        }
      }
      return results;
    });
    for (const label of ["スライドを追加", "削除"]) {
      const samples = changes.filter((r) => r.label === label);
      const layout = samples.map((r) => r.layout).sort((a, b) => a - b)[samples.length >> 1]!;
      console.log(
        JSON.stringify({
          slides: count,
          action: label,
          layoutMs: layout,
          renders: samples.map((r) => r.renders),
          operations: samples.map((r) => r.operations),
        }),
      );
      if (verify) {
        assert.ok(layout < 50, `${label}の処理と配置は50ms以内`);
        for (const sample of samples) {
          assert.equal(sample.renders, 1, "最終的な表示ページを一度だけ描画する");
          assert.equal(sample.operations, 1);
          assert.equal(sample.unchanged, true, "既存のページ内容を変更しない");
        }
      }
    }
  }
});
