import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { readFileSync } from "node:fs";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  inches,
  type Spacing,
  type TextBody,
} from "../../packages/extension-office/src/model.ts";
import { measurementFonts, test } from "../playwright/fixtures.ts";
import { preparePage } from "./browser.ts";
import type { LayoutHost } from "./layout-host.ts";

test.use({ launchOptions: measurementFonts, deviceScaleFactor: 1 });

test("layout-check: 固定行送りで重なる本文を検査し、MCPから標準行送りへ戻せる", async ({ page }, testInfo) => {
  const file = testInfo.outputPath("evaluation-page.js");
  execFileSync("pnpm", [
    "exec",
    "esbuild",
    "tests/visual/layout-host.ts",
    "--bundle",
    "--format=iife",
    "--log-level=error",
    `--outfile=${file}`,
  ]);
  await page.setContent("<!doctype html><meta charset=utf-8><body></body>");
  await page.addScriptTag({ path: file });
  type EvalGlobal = { layoutHost: LayoutHost };
  const deck = createEmptyDeck();
  const text = (id: string, x: number, lineSpacing: Spacing, spaceAfter = 0) =>
    createTextBox(
      id,
      createFrame(x, inches(0.5), inches(3.4), inches(3)),
      createTextBody(
        ["上期の振り返り", "下期の重点施策", "予算の見直し", "質疑応答"].map((line) =>
          createParagraph([createTextRun(line, { size: 2500 })], { lineSpacing, spaceAfter: { kind: "points", value: spaceAfter } }),
        ),
      ),
    );
  const fixed = { kind: "points", value: 150 } as const;
  deck.slides.push(
    createSlide("s", [
      text("overlap", inches(0.3), fixed),
      text("normal", inches(4), { kind: "percent", value: 100000 }),
      text("separated", inches(7.5), fixed, 3000),
      createTextBox(
        "separated-by-alignment",
        createFrame(0, inches(3.8), inches(3), inches(1)),
        createTextBody(
          [
            createParagraph([createTextRun("左", { size: 2500 })], { lineSpacing: fixed, align: "left" }),
            createParagraph([createTextRun("右", { size: 2500 })], { lineSpacing: fixed, align: "right" }),
          ],
          { wrap: false },
        ),
      ),
    ]),
  );
  await page.evaluate((value) => (globalThis as unknown as EvalGlobal).layoutHost.init(value), deck);
  // 配布するMCPと同じく、開いている文書のURIを指定して呼ぶ。
  const call = (name: string, args: Record<string, unknown>) =>
    page.evaluate(([tool, input]) => (globalThis as unknown as EvalGlobal).layoutHost.call(tool, input), [
      name,
      { document: "file:///workspace/deck.ptica.json", ...args },
    ] as const);
  const value = (result: Awaited<ReturnType<LayoutHost["call"]>>) => {
    assert.ok(result.ok, JSON.stringify(result));
    return result.value as Record<string, unknown>;
  };
  const inspect = async (proposalId?: string) => {
    const result = value(await call("inspect_slide", { slideId: "s", ...(proposalId ? { proposalId } : {}) }));
    return (result.issues as { code: string; elementId: string; suggestions: { edit: unknown }[] }[]).filter(
      (issue) => issue.code === "text-line-overlap",
    );
  };
  const issues = await inspect();
  assert.deepEqual(
    issues.map(({ elementId }: { elementId: string }) => elementId),
    ["overlap"],
  );
  const bad = await call("propose_edits", {
    baseVersion: 0,
    label: "行送りの単位誤り",
    edits: [
      {
        type: "composeSlide",
        id: "new",
        layout: {
          type: "absolute",
          children: [
            {
              type: "text",
              id: "items",
              width: 420,
              height: 260,
              text: "議題の1行目\n議題の2行目",
              fontSize: 25,
              lineSpacing: 1.5,
            },
          ],
        },
      },
    ],
  });
  assert.ok(!bad.ok);
  assert.match(bad.error.error, /lineSpacing is fixed in points/u);
  const fixedProposal = value(
    await call("propose_edits", { baseVersion: 0, label: "標準の行送り", edits: [issues[0]!.suggestions[0]!.edit] }),
  );
  assert.deepEqual(await inspect(fixedProposal.proposalId as string), []);
  assert.equal((await inspect()).length, 1);
});

test("layout-check", async ({ page }) => {
  // self-test だけでは、同じ行高の不具合を持つ Web と Web PDF が一致してしまう。
  // フォントの混在で指定行高が膨らまないことを、ブラウザの実測値で独立に確かめる。

  const deck = createEmptyDeck();
  deck.theme.fonts.minor = { latin: "Liberation Serif", eastAsian: "Liberation Sans" };
  const run = (text: string, size = 1800) => createTextRun(text, { size });
  const expected = new Map<string, number>();
  for (const [kind, lineSpacing, height] of [
    ["normal", { kind: "percent", value: 100000 }, 28.8],
    ["wide", { kind: "percent", value: 150000 }, 43.2],
    ["fixed", { kind: "points", value: 3000 }, 40],
  ] satisfies [string, Spacing, number][]) {
    for (const [label, text, bullet] of [
      ["latin-first", "Latin 和文", false],
      ["ea-first", "和文 Latin", false],
      ["bullet", "Latin 和文", true],
    ] as const) {
      const id = `${kind}-${label}`;
      const p = createParagraph([run(text), { type: "break", style: run("").style }, run(text)], {
        lineSpacing,
        endStyle: run("").style,
        ...(bullet ? { bullet: { kind: "char" as const, char: "•", size: 100000 }, indent: -inches(0.2), marginLeft: inches(0.2) } : {}),
      });
      deck.slides.push(createSlide(id, [createTextBox(id, createFrame(0, 0, inches(10), inches(5)), createTextBody([p]))]));
      expected.set(id, height * 2);
    }
  }
  for (const [id, sizes] of [
    ["large-then-small", [3600, 1800]],
    ["small-then-large", [1800, 3600]],
  ] as const) {
    const runs = [run("First", sizes[0]), { type: "break" as const, style: run("", sizes[0]).style }, run("Second", sizes[1])];
    deck.slides.push(
      createSlide(id, [
        createTextBox(
          id,
          createFrame(0, 0, inches(10), inches(5)),
          createTextBody([createParagraph(runs, { endStyle: run("", 4200).style })]),
        ),
      ]),
    );
    expected.set(id, (((36 + 18) * 4) / 3) * 1.2);
  }

  deck.slides.push(
    createSlide("empty-middle", [
      createTextBox(
        "empty-middle",
        createFrame(0, 0, inches(10), inches(5)),
        createTextBody([
          createParagraph(
            [run("First"), { type: "break", style: run("").style }, { type: "break", style: run("", 3600).style }, run("Last")],
            { endStyle: run("").style },
          ),
        ]),
      ),
    ]),
  );
  expected.set("empty-middle", (((18 + 36 + 18) * 4) / 3) * 1.2);
  deck.slides.push(
    createSlide("large-run", [
      createTextBox(
        "large-run",
        createFrame(0, 0, inches(10), inches(5)),
        createTextBody([createParagraph([run("small"), run("LARGE", 3600)])]),
      ),
    ]),
  );

  await preparePage(page);
  // 拡縮しても同じ文書単位の行高になることを確かめる。
  for (const width of [1280, 640]) {
    await page.evaluate(([deck, width]) => window.cupptx.renderDeck(deck, {}, width), [deck, width] as const);
    const heights = await page.evaluate(() =>
      [...document.querySelectorAll<HTMLElement>(".cx-element")].map((el) => ({
        id: el.dataset.elementId!,
        height: el.querySelector(".cx-p")!.getBoundingClientRect().height,
      })),
    );
    const scale = width / 1280;
    for (const { id, height } of heights) {
      if (id === "large-run") {
        assert.ok(height >= 57.6 * scale - 0.1, `大きな文字が行高に反映されていません: ${height}px`);
      } else {
        assert.ok(Math.abs(height - expected.get(id)! * scale) < 0.1, `${id}: 行高 ${height}px / 期待 ${expected.get(id)! * scale}px`);
      }
    }
  }
  console.log("行高の回帰テスト: 13条件 × 2倍率で合格");
  const paragraphDeck = createEmptyDeck();
  paragraphDeck.theme = deck.theme;
  const bodies = new Map<string, TextBody>();
  for (const anchor of ["top", "middle", "bottom"] as const) {
    for (const kind of ["points", "percent"] as const) {
      const id = `${anchor}-${kind}`;
      const spaceBefore: Spacing = { kind, value: kind === "points" ? 1000 : 50000 };
      const body = createTextBody(
        [
          createParagraph([run("First")], { spaceBefore, endStyle: run("").style }),
          createParagraph([run("Second")], { spaceBefore, endStyle: run("").style }),
        ],
        { anchor },
      );
      bodies.set(id, body);
      const control = structuredClone(body);
      control.paragraphs[0]!.spaceBefore = { kind: "points", value: 0 };
      paragraphDeck.slides.push(
        createSlide(id, [
          createTextBox(id, createFrame(0, 0, inches(4), inches(5)), body),
          createTextBox(`${id}-control`, createFrame(inches(5), 0, inches(4), inches(5)), control),
        ]),
      );
    }
  }
  for (const [id, inlines, endSize] of [
    ["empty", [], 3600],
    ["explicit-end", [run("Text")], 3600],
    ["trailing-break", [run("Text"), { type: "break" as const, style: run("").style }], 1800],
    ["wrapped", [run("Wrapping text ".repeat(12))], 1800],
  ] as const) {
    paragraphDeck.slides.push(
      createSlide(id, [
        createTextBox(
          id,
          createFrame(0, 0, inches(2), inches(10)),
          createTextBody([
            createParagraph([...inlines], { endStyle: run("", endSize).style, spaceBefore: { kind: "points", value: 1000 } }),
          ]),
        ),
      ]),
    );
  }
  const table = createTable("table", createFrame(0, 0, inches(8), inches(5)), 1, 2);
  table.cells[0]!.text = structuredClone(bodies.get("top-points")!);
  table.cells[1]!.text = structuredClone(table.cells[0]!.text);
  table.cells[1]!.text.paragraphs[0]!.spaceBefore = { kind: "points", value: 0 };
  paragraphDeck.slides.push(createSlide("table", [table]));
  for (const width of [1280, 640]) {
    await page.evaluate(([deck, width]) => window.cupptx.renderDeck(deck, {}, width), [paragraphDeck, width] as const);
    const scale = width / 1280;
    const boxes = await page.evaluate(() =>
      [...document.querySelectorAll<HTMLElement>(".cx-text")].map((el) => ({
        id: el.closest<HTMLElement>("[data-element-id]")!.dataset.elementId!,
        paragraphs: [...el.querySelectorAll<HTMLElement>(".cx-p")].map((p) => {
          const r = p.getBoundingClientRect();
          return { top: r.top, height: r.height, margin: getComputedStyle(p).marginTop };
        }),
      })),
    );
    for (const [id] of bodies) {
      const actual = boxes.find((b) => b.id === id)!.paragraphs;
      const control = boxes.find((b) => b.id === `${id}-control`)!.paragraphs;
      assert.deepEqual(actual, control, `${id}: 先頭段落の余白が配置へ影響しています`);
      const gap = actual[1]!.top - actual[0]!.top - actual[0]!.height;
      const expectedGap = (id.endsWith("points") ? 40 / 3 : 14.4) * scale;
      assert.ok(Math.abs(gap - expectedGap) < 0.05, `${id}: 後続段落の間隔 ${gap} / ${expectedGap}`);
    }
    for (const id of ["empty", "explicit-end", "trailing-break", "wrapped"]) {
      const p = boxes.find((b) => b.id === id)!.paragraphs[0]!;
      assert.equal(p.margin, "0px");
      if (id === "wrapped") {
        assert.ok(p.height > 57.6 * scale, "折り返しの行高が不足しています");
        assert.ok(Math.abs(p.height / (28.8 * scale) - Math.round(p.height / (28.8 * scale))) < 0.02);
      } else
        assert.ok(Math.abs(p.height - (id === "explicit-end" ? 28.8 : 57.6) * scale) < 0.05, `${id}: 空行・段落末書式の高さ ${p.height}`);
    }
    const cells = boxes.filter((b) => b.id === "table");
    assert.equal(cells.length, 2);
    assert.deepEqual(cells[0]!.paragraphs, cells[1]!.paragraphs, "表セルも先頭の余白を描画しない");
  }
  console.log("段落配置: 先頭・後続の余白、上下中央揃え、空段落、明示的な段落末書式、末尾改行、折り返し、表セル × 2倍率で合格");
  // 同じフォントデータに異なる名前を付けても配置は変わらない。名前別の校正が復活するのを防ぐ。
  const aliases = ["Yu Gothic", "Meiryo UI", "cupptx-alias"];
  // FontFaceは.ttc（コレクション）を読めないので、既定のsans-serifに依存せず単独のフォントファイルを選ぶ。
  const fontFile = execFileSync("fc-match", ["-f", "%{file}", "Liberation Sans"], { encoding: "utf8" }).trim();
  // 数十MBのフォントもあるため、1バイトずつの配列にせず文字列で渡す。
  await page.evaluate(
    async ({ names, data }) => {
      const bytes = Uint8Array.from(atob(data), (char) => char.charCodeAt(0));
      for (const name of names) {
        const face = new FontFace(name, bytes);
        document.fonts.add(await face.load());
      }
    },
    { names: aliases, data: readFileSync(fontFile).toString("base64") },
  );
  for (const value of [100000, 150000]) {
    const equivalent = createEmptyDeck();
    for (const name of aliases) {
      const text = createTextRun("Same font data", {
        size: 1800,
        fonts: { latin: { kind: "name", value: name }, eastAsian: { kind: "name", value: name } },
      });
      equivalent.slides.push(
        createSlide(name, [
          createTextBox(
            name,
            createFrame(0, 0, inches(8), inches(3)),
            createTextBody([createParagraph([text], { endStyle: text.style, lineSpacing: { kind: "percent", value } })]),
          ),
        ]),
      );
    }
    for (const width of [1280, 640]) {
      // ページ上の位置による座標の浮動小数点誤差を避け、同じ原点で比較する。
      const measured = [];
      for (const slide of equivalent.slides) {
        const single = { ...equivalent, slides: [slide] };
        const [boxes] = await page.evaluate(([deck, width]) => window.cupptx.renderDeck(deck, {}, width), [single, width] as const);
        measured.push(boxes!);
      }
      for (const boxes of measured.slice(1))
        assert.deepEqual(boxes[0]!.paragraphs, measured[0]![0]!.paragraphs, "同じフォントデータの配置がフォント名で変わっています");
    }
  }
  console.log("フォント名への非依存: 同一データの3別名 × 2行間 × 2倍率で合格");

  // 通常行は上下の寸法の比で基準線を置く。合計が異なっても比が同じなら位置は変わらない。
  // 最後の2条件はWindows PowerPointとのメイリオ系比較で位置差が出た寸法。
  for (const [size, value, ascent, descent, want] of [
    [1800, 100000, 1.05, 0.35, 21.6],
    [1800, 150000, 1.05, 0.35, 32.4],
    [3200, 80000, 1.05, 0.35, 30.72],
    [1800, 100000, 0.75, 0.25, 21.6],
    [2400, 100000, 1.06005859375, 0.43994140625, 27.1375],
    [2400, 100000, 1.06005859375, 0.2099609375, 32.05105728565937],
  ] as const) {
    const metrics = { "cupptx-alias": { ascent, descent } };
    const style = {
      size,
      fonts: { latin: { kind: "name", value: "cupptx-alias" }, eastAsian: { kind: "name", value: "cupptx-alias" } },
    } as const;
    const text = createTextRun("Baseline", style);
    const single = createEmptyDeck();
    single.slides.push(
      createSlide("s", [
        createTextBox(
          "b",
          createFrame(0, 0, inches(8), inches(3)),
          createTextBody([createParagraph([text], { endStyle: text.style, lineSpacing: { kind: "percent", value } })], {
            insets: { left: 0, top: 0, right: 0, bottom: 0 },
          }),
        ),
      ]),
    );
    await page.evaluate(([deck, metrics]) => window.cupptx.renderDeck(deck, {}, 1280, metrics), [single, metrics] as const);
    const baseline = await page.evaluate(() => {
      const p = document.querySelector<HTMLElement>(".cx-p")!;
      // 字形と同じ要素（.cx-lines の中）に置いた大きさ 0 の印は、行の基準線の位置に来る。
      const marker = document.createElement("span");
      Object.assign(marker.style, { display: "inline-block", width: "0", height: "0" });
      p.querySelector(".cx-lines")!.prepend(marker);
      const top = marker.getBoundingClientRect().top - p.getBoundingClientRect().top;
      marker.remove();
      return top;
    });
    assert.ok(Math.abs(baseline - want) < 0.05, `基準線が式の位置にありません: ${size / 100}pt ${value / 1000}% ${baseline} / ${want}`);
  }
  console.log("フォントの寸法による基準線: 6条件で期待位置と一致");
});
