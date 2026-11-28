import { parseArgs } from "node:util";
import { checkArgs, measurementFonts, serverURL, test } from "../../browser/fixtures.ts";

test.use({
  viewport: { width: 1600, height: 900 },
  launchOptions: measurementFonts,
});
test("perf-check", async ({ context }) => {
  // プレイグラウンドで、入力1回の描画の時間がデッキの大きさに左右されないことを確かめる。
  //
  // usage: pnpm browser-check perf-check            計測して表示する
  //        pnpm browser-check perf-check --assert   基準（下の BUDGET）を超えたら失敗する
  //
  // 「JS」は入力の処理から DOM を作り終えるまで、「配置まで」はレイアウトの確定まで。
  // 「次フレーム」は requestAnimationFrame とタイマーの待ち時間も含む参考値で、画面への提示完了を保証する値ではない。
  // 値はマシンの速さに依存するので、同じマシンでの比較に使う。

  const { values } = parseArgs({ args: checkArgs(), options: { assert: { type: "boolean" } } });

  /** 入力とレイアウトの処理を60Hzの1フレーム分に収め、2枚との差を小さく保つ。描画待ち時間は判定しない。 */
  const BUDGET = { frameMs: 16.7, slopeMs: 2 };

  interface Result {
    deck: string;
    slides: number;
    elements: number;
    inputJs: number;
    inputLayout: number;
    inputFrame: number;
    slideSwitch: number;
    /** 縮小する本文の、入力後の縮小率。 */
    fontScale: number | undefined;
  }

  /** shrink を指定すると、編集する図形を「はみ出したら文字を縮小」にし、高さを縮めて縮小が必要な状態で測る。 */
  async function measure(deck: string | undefined, label: string, editId: string, shrink = false): Promise<Result> {
    const url = serverURL(deck ? "large" : "playground");
    const page = await context.newPage();
    try {
      await page.goto(url);
      await page.locator(".pg-canvas .cx-slide").waitFor();
      if (shrink)
        await page.evaluate((id) => {
          const pg = window.playground;
          const el = pg.canvas.editor.deck.slides[pg.canvas.slideIndex]!.elements.find((e) => e.id === id)!;
          const result = pg.canvas.editor.transact({
            operations: [
              { type: "setTextBodyProps", elementId: id, props: { autofit: { kind: "shrinkText" }, wrap: true } },
              { type: "setElementProps", elementId: id, props: { frame: { ...el.frame, cy: Math.round(el.frame.cy / 3) } } },
            ],
          });
          if (!result.ok) throw new Error(JSON.stringify(result.errors));
        }, editId);
      await page.evaluate((id) => window.playground.canvas.startEditing(id), editId);
      await page.waitForSelector('[contenteditable="true"]');
      const result = await page.evaluate(async () => {
        const pg = window.playground;
        const nextFrame = () => new Promise((ok) => requestAnimationFrame(() => setTimeout(ok, 0)));
        const median = (values: number[]) => values.toSorted((a, b) => a - b)[values.length >> 1]!;
        await nextFrame();
        const js: number[] = [];
        const layout: number[] = [];
        const frame: number[] = [];
        for (let i = 0; i < 30; i++) {
          const start = performance.now();
          document
            .querySelector('[contenteditable="true"]')!
            .dispatchEvent(new InputEvent("beforeinput", { inputType: "insertText", data: "あ", bubbles: true, cancelable: true }));
          js.push(performance.now() - start);
          // フレームの時刻を待たず、入力が要求したレイアウトの計算をここで完了させる。
          document.querySelector(".pg-canvas .cx-slide")!.getBoundingClientRect();
          layout.push(performance.now() - start);
          await nextFrame();
          frame.push(performance.now() - start);
        }
        // 編集を終えて、スライドを切り替える時間。
        document.querySelector('[contenteditable="true"]')!.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
        await nextFrame();
        const switches: number[] = [];
        for (let i = 0; i < 10; i++) {
          const start = performance.now();
          pg.canvas.selectSlide(pg.canvas.slideIndex === 0 ? 1 : 0);
          await nextFrame();
          switches.push(performance.now() - start);
        }
        return {
          fontScale: (() => {
            const p = window.playground;
            const body = p.canvas.editor.deck.slides
              .flatMap((slide) => slide.elements)
              .find((e) => e.type === "shape" && e.text?.autofit.kind === "shrinkText");
            return body?.type === "shape" && body.text?.autofit.kind === "shrinkText" ? body.text.autofit.fontScale : undefined;
          })(),
          slides: document.querySelectorAll(".pg-thumb").length,
          elements: document.querySelectorAll("*").length,
          inputJs: median(js),
          inputLayout: median(layout),
          inputFrame: median(frame),
          slideSwitch: median(switches),
        };
      });
      return { deck: label, ...result };
    } finally {
      await page.close();
    }
  }

  const results = [
    await measure(undefined, "サンプル", "body"),
    await measure("apps/playground/decks/large.ts", "大きなデッキ", "body-0"),
    await measure(undefined, "縮小する本文", "body", true),
  ];
  console.log("デッキ          枚数  DOM要素  入力(JS)  配置まで  次フレーム(参考)  スライド切替(参考)");
  for (const r of results) {
    console.log(
      `${r.deck.padEnd(10)} ${String(r.slides).padStart(5)} ${String(r.elements).padStart(8)} ${r.inputJs.toFixed(1).padStart(8)}ms ${r.inputLayout.toFixed(1).padStart(8)}ms ${r.inputFrame.toFixed(1).padStart(15)}ms ${r.slideSwitch.toFixed(1).padStart(17)}ms`,
    );
  }
  const [small, large, shrink] = results as [Result, Result, Result];
  const problems = [
    ...(shrink.fontScale === undefined || shrink.fontScale >= 100000 ? ["縮小する本文が縮小されていません"] : []),
    ...(shrink.inputLayout > BUDGET.frameMs ? [`縮小する本文の入力とレイアウトが ${BUDGET.frameMs}ms を超えました`] : []),
    ...(large.inputLayout > BUDGET.frameMs ? [`大きなデッキの入力とレイアウトが ${BUDGET.frameMs}ms を超えました`] : []),
    ...(large.inputJs - small.inputJs > BUDGET.slopeMs ? [`入力の時間がデッキの大きさで ${BUDGET.slopeMs}ms 以上増えました`] : []),
  ];
  for (const p of problems) console.log(`NG  ${p}`);
  if (values.assert && problems.length) throw new Error(problems.join("\n"));
});
