import assert from "node:assert/strict";
import { mkdir, writeFile } from "node:fs/promises";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextRun,
  points,
} from "@ptica/extension-office/model";
import { pinSlideSidebar } from "../../playwright/editor-controls.ts";
import { checkArgs, serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1600, height: 1000 } });

test("scale-check", async ({ context }) => {
  const profiling = checkArgs().includes("--profile");
  await mkdir("out", { recursive: true });
  const url = serverURL("playground");

  const page = await context.newPage();
  page.on("pageerror", (error) => console.error(error));
  await page.goto(url);
  await page.locator(".pg-canvas .cx-slide").waitFor();
  const results = [];
  // Typing and dragging must not grow with the document, so every case has the same budget for them. Opening a
  // document checks, copies and freezes every element and draws every shape on the current slide, so its time grows
  // with the document. The decks with 1000 shapes on a slide and with 1000 slides are here to show that typing and
  // dragging grow with neither; their looser limits for opening catch only a regression that makes opening them about
  // twice as slow.
  for (const [slides, count, openBudget] of [
    [2, 20, 600],
    [2, 1000, 1000],
    [40, 100, 600],
    [1000, 20, 2000],
  ] as const) {
    const deck = createEmptyDeck();
    for (let s = 0; s < slides; s++)
      deck.slides.push(
        createSlide(
          `s${s}`,
          Array.from({ length: count }, (_, i) => {
            const el = createShape(
              `s${s}e${i}`,
              "rect",
              createFrame(points(10 + (i % 20) * 35), points(10 + (Math.floor(i / 20) % 15) * 25), points(30), points(20)),
            );
            // The text fits, so that no overflow mark takes the press of the drag below.
            el.text = createTextBody([createParagraph([createTextRun("文字", { size: 600 })])]);
            return el;
          }),
        ),
      );
    const initial = await page.evaluate((deck) => {
      const ui = window.playground;
      const t = performance.now();
      ui.replaceDocument(deck, {});
      document.querySelector(".pg-canvas")!.getBoundingClientRect();
      return { initial: performance.now() - t, initialThumbnails: document.querySelectorAll(".pg-thumb .cx-element").length };
    }, deck);
    // Lets the drawing that follows the first one, such as the slide list, finish before the measured steps.
    await page.waitForTimeout(250);
    const cdp = await page.context().newCDPSession(page);
    if (profiling) {
      await cdp.send("Profiler.enable");
      await cdp.send("Profiler.start");
    }
    const result = await page.evaluate(async () => {
      const ui = window.playground;
      const next = () => new Promise<void>((r) => requestAnimationFrame(() => r()));
      const before = JSON.stringify(ui.canvas.editor.deck);
      ui.canvas.startEditing("s0e0");
      const root = document.querySelector<HTMLElement>('[contenteditable="true"]')!;
      // Find the canvas before timing: in large documents the slide list precedes it in the DOM, and searching it on
      // every sample took several milliseconds that the editor never spends.
      const canvas = document.querySelector(".pg-canvas")!;
      const samples = [];
      for (let i = 0; i < 20; i++) {
        const t = performance.now();
        root.dispatchEvent(new InputEvent("beforeinput", { inputType: "insertText", data: "あ", bubbles: true, cancelable: true }));
        canvas.getBoundingClientRect();
        samples.push(performance.now() - t);
        await next();
      }
      const stableFocus = document.activeElement === root;
      ui.canvas.exitMode("text");
      const after = JSON.stringify(ui.canvas.editor.deck);
      ui.canvas.undo();
      const undone = JSON.stringify(ui.canvas.editor.deck) === before;
      ui.canvas.redo();
      const redone = JSON.stringify(ui.canvas.editor.deck) === after;
      return { stableFocus, undone, redone, input: samples.slice(2).sort((a, b) => a - b)[9]!, dom: document.querySelectorAll("*").length };
    });
    const beforeMove = await page.evaluate(() => JSON.stringify(window.playground.canvas.editor.deck));
    const dragWatch = await page.evaluateHandle(() => {
      const samples: number[] = [];
      const canvas = document.querySelector(".pg-canvas")!;
      let start = 0;
      const begin = () => {
        start = performance.now();
      };
      const end = () => {
        canvas.getBoundingClientRect();
        samples.push(performance.now() - start);
      };
      window.addEventListener("pointermove", begin, true);
      window.addEventListener("pointermove", end);
      return { samples, begin, end };
    });
    const target = page.locator(".pg-canvas .cx-element").last();
    const box = (await target.boundingBox())!;
    await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2);
    await page.mouse.down();
    for (let i = 1; i <= 20; i++) await page.mouse.move(box.x + box.width / 2 + i * 2, box.y + box.height / 2 + i);
    await page.mouse.up();
    const drag = await dragWatch.evaluate(({ samples, begin, end }) => {
      window.removeEventListener("pointermove", begin, true);
      window.removeEventListener("pointermove", end);
      return samples.slice(2).sort((a, b) => a - b)[9]!;
    });
    if (profiling) {
      const { profile } = await cdp.send("Profiler.stop");
      await writeFile(`out/scale-${slides}-${count}.cpuprofile`, JSON.stringify(profile));
    }
    await cdp.detach();
    const moved = await page.evaluate((before) => {
      const ui = window.playground;
      const after = JSON.stringify(ui.canvas.editor.deck);
      ui.canvas.undo();
      const undone = JSON.stringify(ui.canvas.editor.deck) === before;
      ui.canvas.redo();
      return after !== before && undone && JSON.stringify(ui.canvas.editor.deck) === after;
    }, beforeMove);
    await pinSlideSidebar(page);
    await page.locator(".pg-thumb").last().scrollIntoViewIfNeeded();
    await page.locator(".pg-thumb").last().locator(".cx-element").first().waitFor();
    // Idle time draws the other thumbnails; wait until every one is drawn.
    await page.waitForFunction((total) => document.querySelectorAll(".pg-thumb .cx-element").length === total, slides * count, {
      timeout: 120_000,
    });
    const thumbnails = await page.locator(".pg-thumb .cx-element").count();
    assert.ok(result.stableFocus && result.undone && result.redone && moved, "編集ホスト・フォーカスと入力・移動のUndo/Redoを保持する");
    // Opening a document leaves the thumbnails to idle time, which then draws every one; the list keeps them whether it
    // is open or scrolled (see "閉じた一覧でも全件を生成" in scroll-check). Check that this holds at this scale.
    assert.equal(initial.initialThumbnails, 0, "Opening the document draws no thumbnail before the editor shows");
    assert.equal(thumbnails, slides * count, "Idle time draws every thumbnail and the list keeps them");
    const entry = { slides, count, ...initial, drag, thumbnails, ...result };
    results.push(entry);
    console.log(entry);
    if (checkArgs().includes("--assert")) {
      assert.ok(result.input < 16.7, "文字入力と同期レイアウトは16.7ms以内");
      assert.ok(drag < 16.7, "ドラッグと同期レイアウトは16.7ms以内");
      assert.ok(initial.initial < openBudget, `Opening a deck of ${slides} slides x ${count} shapes takes less than ${openBudget} ms`);
    }
  }
  await writeFile("out/scale-results.json", JSON.stringify(results, null, 2));
});
