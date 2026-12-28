import { createChart } from "@ptica/extension-chart";
import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createParagraph,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
} from "@ptica/extension-office/model";
import { PNG } from "pngjs";
import { describe, expect, it } from "vitest";
import { normalize } from "./anchors.ts";
import {
  assertSameSize,
  assessSlide,
  type BoxReport,
  compareBoxes,
  compareChartText,
  compareLines,
  comparePixels,
  DEFAULT_LIMITS,
  type PdfTextItem,
  parseLimits,
  summarizeBoxes,
} from "./compare.ts";

const line = (text: string, y = 30, width = 50): PdfTextItem => ({ text, x: 10, y, width, height: 20 });
const source = [line("ABC"), line("DEF", 60)];
const matching = { boxes: [], issues: [], diffRatio: 0, regions: [], missingContent: [], chartTexts: [] };
const messages = (box: BoxReport) => box.issues.map((issue) => issue.message);
const compare = (other: PdfTextItem[]) => compareLines(source, other, DEFAULT_LIMITS);

describe("一致判定", () => {
  it("同じ行は合格し、同じ文字数の別の文章は一致にしない", () => {
    expect(compare(source).issues).toEqual([]);
    expect(compare([line("XYZ"), line("UVW", 60)]).breaksMatch).toBe(false);
  });
  it("文字が同じでも折り返しの位置が変われば一致にしない", () => {
    const moved = compare([line("AB"), line("CDEF", 60)]);
    expect(moved.breaksMatch).toBe(false);
    expect(moved.issues).not.toEqual([]);
    expect(compare([line("ABCDEF")]).breaksMatch).toBe(false);
  });
  it("全体の平行移動を検出する", () => {
    const result = compare(source.map((l) => ({ ...l, x: l.x + 30, y: l.y + 30 })));
    expect(result.pitchError).toBe(0);
    expect(result.positionMax).toBe(30);
    expect(result.issues).not.toEqual([]);
    expect(result.xMax).toBe(30);
    expect(result.yMax).toBe(30);
    expect(result.lines.map((l) => [l.dx, l.dy, l.dPitch])).toEqual([
      [-30, -30, null],
      [-30, -30, 0],
    ]);
  });
  it("leaves lines with other text unmeasured instead of counting them as zero error", () => {
    const reports = [compare(source), compare([line("XYZ")]), compare([line("ABC", 32), line("DEF", 64)])].map((r, i) => ({
      elementId: String(i),
      ...r,
      empty: false,
      passed: r.issues.length === 0,
    }));
    expect(reports[1]!.lines).toEqual([]);
    const summary = summarizeBoxes(reports, DEFAULT_LIMITS);
    expect(summary.total).toBe(3);
    expect(summary.passed).toBe(1);
    expect(summary.breaksMatched).toBe(2);
    expect(summary.position).toEqual({ measured: 2, passed: 1, max: 4, mean: 2 });
    expect(summary.pitch).toEqual({ measured: 2, passed: 1, max: 2, mean: 1 });
    expect(summary.width.passed).toBe(2);
  });
  it("逆向きの幅の誤差を相殺しない", () => {
    const result = compare([line("ABC", 30, 60), line("DEF", 60, 40)]);
    expect(result.widthError).toBe(0);
    expect(result.widthAbsMean).toBe(10);
    expect(result.widthMax).toBe(10);
    expect(result.issues).not.toEqual([]);
  });
  it("空行を比較前に捨てず、空行の欠落による後続の位置ずれも検出する", () => {
    expect(compareLines([line("ABC"), line("", 60, 0), line("DEF", 90)], source, DEFAULT_LIMITS).breaksMatch).toBe(false);
    expect(compare([line("ABC"), line("DEF", 90)]).pitchMax).toBe(30);
  });
  it("ページ数・寸法の違いを切り詰めず拒否する", () => {
    expect(() => assertSameSize([6], [5], "ページ数")).toThrow("ページ数が一致しません");
    expect(() => assertSameSize([1280, 720], [1280, 700], "画像サイズ")).toThrow("画像サイズが一致しません");
    expect(() => comparePixels(new PNG({ width: 10, height: 10 }), new PNG({ width: 10, height: 11 }))).toThrow("画像サイズが一致しません");
  });
  it("許容値と不正な座標を検査する", () => {
    expect(parseLimits({ widthPx: 2 }, DEFAULT_LIMITS).widthPx).toBe(2);
    for (const [v, message] of [
      [{ unknown: 1 }, "許容値が不正です: unknown"],
      [{ widthPx: -1 }, "許容値が不正です: widthPx"],
      [{ pixelRatio: 2 }, "許容値が不正です: pixelRatio"],
      [{ pitchPx: Infinity }, "許容値が不正です: pitchPx"],
      [[], "許容値はオブジェクトで指定してください"],
    ] as const) {
      expect(() => parseLimits(v, DEFAULT_LIMITS)).toThrow(message);
    }
    expect(compare([line("ABC", NaN), line("DEF", 60)]).issues).not.toEqual([]);
    expect(assessSlide(matching, DEFAULT_LIMITS).passed).toBe(true);
    expect(assessSlide({ ...matching, diffRatio: 0.02 }, DEFAULT_LIMITS).passed).toBe(false);
    expect(assessSlide({ ...matching, diffRatio: NaN }, DEFAULT_LIMITS).passed).toBe(false);
  });
});

describe("測定対象の欠落", () => {
  function setup() {
    const deck = createEmptyDeck();
    const box = createTextBox("b", createFrame(0, 0, 952500, 952500), createTextBody([createParagraph([createTextRun("ABC")])]));
    deck.slides.push(createSlide("s", [box]));
    const layout = [{ elementId: "b", paragraphs: [], overflow: false }];
    return { deck, box, layout };
  }
  it("観測した位置ずれと、空行・対応付けの制約を別々に記録する", () => {
    const { deck, box, layout } = setup();
    const compare = () => compareBoxes(deck, 0, layout, [line("ABC", 32)], [line("ABC", 30)], 1280, DEFAULT_LIMITS).boxes[0]!;
    expect(compare()).toMatchObject({ passed: false, differences: ["position"], measurementIssues: [] });
    box.text!.paragraphs.push(createParagraph([]));
    expect(compare()).toMatchObject({ passed: false, differences: ["position"], measurementIssues: ["trailing-empty-line"] });
    deck.slides[0]!.elements.push({ ...box, id: "overlap" });
    expect(compare().measurementIssues).toContain("ambiguous-assignment");
    expect(compare().differences).not.toContain("position");
  });
  it("同じ本文の折り返し差と参照本文が異なる場合を区別する", () => {
    const { deck, box, layout } = setup();
    box.text!.paragraphs = [createParagraph([createTextRun("ABCDEF")])];
    const wrapping = compareBoxes(deck, 0, layout, source, [line("ABCDEF")], 1280, DEFAULT_LIMITS).boxes[0]!;
    expect(wrapping.differences).toEqual(["line-breaks"]);
    expect(wrapping.measurementIssues).toEqual([]);
    const changed = compareBoxes(deck, 0, layout, source, [line("OTHER")], 1280, DEFAULT_LIMITS).boxes[0]!;
    expect(changed.measurementIssues).toContain("reference-text-mismatch");
    expect(changed.differences).not.toContain("line-breaks");
  });
  it("グラフの枠の中の文字はテキストボックスへ割り当てず、要素の領域で比べる", () => {
    const { deck, layout } = setup();
    deck.slides[0]!.elements.push(
      createChart("c", createFrame(1905000, 0, 1905000, 952500), {
        kind: "bar",
        title: "",
        categories: ["A"],
        series: [{ name: "系列", values: [1], color: { kind: "rgb", value: "000000" } }],
      }),
    );
    // グラフの枠（x 200〜400px）の中の目盛りの文字。
    const tick = { text: "10", x: 250, y: 30, width: 10, height: 20 };
    const result = compareBoxes(deck, 0, layout, [line("ABC"), tick], [line("ABC"), tick], 1280, DEFAULT_LIMITS);
    expect(result.issues).toEqual([]);
    expect(result.boxes[0]!.passed).toBe(true);
  });
  it("detects text that both PDFs lack by comparing them with the document", () => {
    const { deck, box, layout } = setup();
    box.text!.paragraphs = [createParagraph([createTextRun("ABC DEF")])];
    const result = compareBoxes(deck, 0, layout, [line("ABC")], [line("ABC")], 1280, DEFAULT_LIMITS);
    expect(result.boxes[0]!.passed).toBe(false);
    expect(messages(result.boxes[0]!)).toContain("Web の PDF の文字列が文書と一致しません");
  });
  it("compares the text of a bulleted paragraph with the document as well", () => {
    const { deck, box, layout } = setup();
    box.text!.paragraphs = [createParagraph([createTextRun("ABC DEF")], { bullet: { kind: "char", char: "•", size: 100000 } })];
    expect(compareBoxes(deck, 0, layout, [line("• ABC DEF")], [line("• ABC DEF")], 1280, DEFAULT_LIMITS).boxes[0]!.passed).toBe(true);
    const result = compareBoxes(deck, 0, layout, [line("• ABC")], [line("• ABC")], 1280, DEFAULT_LIMITS);
    expect(result.boxes[0]!.passed).toBe(false);
    expect(messages(result.boxes[0]!)).toContain("Web の PDF の文字列が文書と一致しません");
  });
  it("重なったボックスへの曖昧な割り当てを報告する", () => {
    const { deck, box, layout } = setup();
    deck.slides[0]!.elements.push({ ...box, id: "overlap" });
    const result = compareBoxes(deck, 0, layout, [line("ABC")], [line("ABC")], 1280, DEFAULT_LIMITS);
    expect(result.issues.some((issue) => issue.includes("一意に割り当てられません"))).toBe(true);
  });
  it("枠の右端にぶら下がる単独の句読点も、本文のボックスに割り当てる", () => {
    const { deck, box, layout } = setup();
    box.text!.paragraphs = [createParagraph([createTextRun("ABC。")])];
    const items = [line("ABC", 30, 90), { ...line("。", 30, 20), x: 100 }];
    const result = compareBoxes(deck, 0, layout, items, items, 1280, DEFAULT_LIMITS, [
      { slideId: "s", elementId: "b", text: "。", edge: "end" },
    ]);
    expect(result.issues).toEqual([]);
    expect(result.boxes[0]!.passed).toBe(true);
    expect(result.boxes[0]!.anchors[0]!.ours?.x).toBe(120);
    const reordered = compareBoxes(deck, 0, layout, [...items].reverse(), items, 1280, DEFAULT_LIMITS, [
      { slideId: "s", elementId: "b", text: "。", edge: "end" },
    ]);
    expect(reordered.boxes[0]!.passed).toBe(true);
  });
  it("DOM と PDF の欠落、文字あふれを合格にしない", () => {
    const { deck, layout } = setup();
    expect(compareBoxes(deck, 0, layout, [line("ABC")], [line("ABC")], 1280, DEFAULT_LIMITS).boxes[0]!.passed).toBe(true);
    expect(compareBoxes(deck, 0, [], [line("ABC")], [line("ABC")], 1280, DEFAULT_LIMITS).boxes[0]!.passed).toBe(false);
    expect(compareBoxes(deck, 0, layout, [], [], 1280, DEFAULT_LIMITS).boxes[0]!.passed).toBe(false);
    expect(compareBoxes(deck, 0, [{ ...layout[0]!, overflow: true }], source, source, 1280, DEFAULT_LIMITS).boxes[0]!.passed).toBe(false);
  });
  it("checks text in a group and leaves transformed text and a trailing empty line unverified", () => {
    const { deck, box, layout } = setup();
    deck.slides[0]!.elements = [createGroup("g", [box])];
    expect(compareBoxes(deck, 0, layout, [line("ABC")], [line("ABC")], 1280, DEFAULT_LIMITS).boxes[0]!.passed).toBe(true);
    deck.slides[0]!.elements[0]!.frame.rot = 60000;
    expect(compareBoxes(deck, 0, layout, source, source, 1280, DEFAULT_LIMITS).boxes[0]!.passed).toBe(false);
    deck.slides[0]!.elements = [box];
    box.text!.paragraphs.push(createParagraph([]));
    expect(messages(compareBoxes(deck, 0, layout, source, source, 1280, DEFAULT_LIMITS).boxes[0]!)).toContain(
      "末尾の空行は PDF から検証できません",
    );
  });
});

it("表の各セルを別々に照合し、隣のセルの同じ文字で欠落を埋め合わせない", () => {
  const deck = createEmptyDeck();
  const table = createTable("table", createFrame(0, 0, 1905000, 952500), 1, 2);
  for (const cell of table.cells) cell.text = createTextBody([createParagraph([createTextRun("ABC")])]);
  deck.slides.push(createSlide("s", [table]));
  const layout = table.cells.map((c) => ({ elementId: table.id, cellId: c.id, paragraphs: [], overflow: false }));
  const items = [line("ABC"), { ...line("ABC"), x: 110 }];
  const report = compareBoxes(deck, 0, layout, items, items, 1280, DEFAULT_LIMITS);
  expect(report.issues).toEqual([]);
  expect(report.boxes.map((b) => b.passed)).toEqual([true, true]);
  const missing = compareBoxes(deck, 0, layout, items.slice(0, 1), items.slice(0, 1), 1280, DEFAULT_LIMITS);
  expect(missing.boxes.map((b) => b.passed)).toEqual([true, false]);
  expect(compareBoxes(deck, 0, layout.slice(0, 1), items, items, 1280, DEFAULT_LIMITS).boxes[1]!.passed).toBe(false);
});

describe("a table cell without text", () => {
  const deck = createEmptyDeck();
  const table = createTable("table", createFrame(0, 0, 1905000, 952500), 1, 2);
  const [filled, empty] = table.cells;
  filled!.text = createTextBody([createParagraph([createTextRun("ABC")])]);
  deck.slides.push(createSlide("s", [table]));
  const layout = table.cells.map((c) => ({ elementId: table.id, cellId: c.id, paragraphs: [], overflow: false }));
  const text = [line("ABC")];
  const stray = [...text, { ...line("X"), x: 110 }];
  const compareCells = (ours: PdfTextItem[], reference: PdfTextItem[], measured = layout) =>
    compareBoxes(deck, 0, measured, ours, reference, 1280, DEFAULT_LIMITS).boxes;

  it("passes when neither PDF has text there, without counting as matched line breaks", () => {
    const boxes = compareCells(text, text);
    expect(boxes.map((b) => [b.elementId, b.passed, b.empty])).toEqual([
      [filled!.id, true, false],
      [empty!.id, true, true],
    ]);
    expect(summarizeBoxes(boxes, DEFAULT_LIMITS)).toMatchObject({
      total: 2,
      passed: 2,
      empty: 1,
      breaksMatched: 1,
      position: { measured: 1 },
    });
  });
  it("fails when either PDF has text there", () => {
    expect(compareCells(stray, text)[1]).toMatchObject({ passed: false, empty: false });
    expect(compareCells(text, stray)[1]).toMatchObject({ passed: false, empty: false });
    expect(compareCells(stray, stray)[1]).toMatchObject({ passed: false, empty: false });
  });
  it("fails when text may belong to it or to an element over it", () => {
    const covered = createEmptyDeck();
    const over = createTextBox("box", createFrame(952500, 0, 952500, 952500), createTextBody([createParagraph([])]));
    covered.slides.push(createSlide("s", [table, over]));
    const measured = [...layout, { elementId: "box", paragraphs: [], overflow: false }];
    expect(compareBoxes(covered, 0, measured, stray, text, 1280, DEFAULT_LIMITS).boxes.map((b) => b.passed)).toEqual([true, false, false]);
  });
  it("fails when its box is missing from the DOM or overflows", () => {
    expect(compareCells(text, text, layout.slice(0, 1))[1]!.passed).toBe(false);
    expect(compareCells(text, text, [layout[0]!, { ...layout[1]!, overflow: true }])[1]!.passed).toBe(false);
  });
});

it("非表示番号を文字の欠落と誤認せず、誤って描かれた番号は検出する", () => {
  const deck = createEmptyDeck();
  const number = createTextBox("number", createFrame(0, 0, 1000000, 1000000), createTextBody([createParagraph([createTextRun("1")])]));
  number.pageNumber = { visible: false };
  deck.slides = [createSlide("s", [number])];
  const hidden = compareBoxes(deck, 0, [], [], [], 1280, DEFAULT_LIMITS);
  expect(hidden.boxes).toEqual([]);
  expect(hidden.issues).toEqual([]);
  expect(compareBoxes(deck, 0, [], [line("1")], [], 1280, DEFAULT_LIMITS).issues.length).toBeGreaterThan(0);
});

describe("text of a chart", () => {
  const px = (v: number) => v * 9525;
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createChart("sales", createFrame(px(200), px(100), px(800), px(500)), {
        kind: "bar",
        title: "",
        categories: ["A"],
        series: [{ name: "B", values: [1], color: { kind: "rgb", value: "000000" } }],
      }),
    ]),
  );
  const item = (text: string, x: number, y: number, width: number, clockwiseDegrees?: number): PdfTextItem => ({
    text,
    x,
    y,
    width,
    height: 16,
    ...(clockwiseDegrees === undefined ? {} : { clockwiseDegrees }),
  });
  const axis = (...ticks: string[]) => ticks.map((text, i) => item(text, 210, 550 - i * 40, text.length * 8));
  const compareText = (ours: PdfTextItem[], reference: PdfTextItem[]) => compareChartText(deck, 0, ours, reference, 1280);
  const matched = [{ elementId: "sales", missingFromWeb: [], missingFromReference: [] }];

  it("names a label that one side lacks", () => {
    const chartTexts = compareText(axis("0", "10", "20"), axis("0", "10", "20", "30"));
    expect(chartTexts).toEqual([{ elementId: "sales", missingFromWeb: ["30"], missingFromReference: [] }]);
    expect(assessSlide({ ...matching, chartTexts }, DEFAULT_LIMITS)).toEqual({
      content: false,
      layout: true,
      appearance: true,
      passed: false,
    });
    expect(compareText(axis("0", "10", "20", "30"), axis("0", "10", "20"))).toEqual([
      { elementId: "sales", missingFromWeb: [], missingFromReference: ["30"] },
    ]);
  });

  it("names the ticks of an axis with another step", () => {
    expect(compareText(axis("0", "2", "4", "6"), axis("0", "3", "6"))).toEqual([
      { elementId: "sales", missingFromWeb: ["3"], missingFromReference: ["2", "4"] },
    ]);
  });

  it("counts a repeated label", () => {
    expect(compareText(axis("0", "10"), axis("0", "10", "10"))).toEqual([
      { elementId: "sales", missingFromWeb: ["10"], missingFromReference: [] },
    ]);
  });

  it("matches the same labels in another order and split into other fragments", () => {
    const web = [
      item("⼀", 300, 580, 16),
      item("⽉", 316, 580, 16),
      item(" ", 332, 580, 268),
      item("⼆", 600, 580, 16),
      item("⽉", 616, 580, 16),
      item("製品", 500, 595, 32),
      item("A", 532, 595, 9),
      item("製品", 565, 595, 32),
      item("⻄", 597, 595, 16),
      ...axis("0", "10"),
    ];
    const reference = [
      ...axis("0", "10"),
      item("製品西", 564, 594.7, 48),
      item("製品A", 499, 594.7, 41),
      item("二月", 599, 579.6, 32),
      item("一月", 299, 579.6, 32),
    ];
    const chartTexts = compareText(web, reference);
    expect(chartTexts).toEqual(matched);
    expect(assessSlide({ ...matching, chartTexts }, DEFAULT_LIMITS).passed).toBe(true);
  });

  it("joins the fragments of an axis title that runs upwards", () => {
    const web = [item("⾦", 220, 400, 16, -90), item("額（千円）", 220, 384, 80, -90), ...axis("0", "10")];
    expect(compareText(web, [item("金額（千円）", 220, 400, 96, -90), ...axis("0", "10")])).toEqual(matched);
    expect(compareText(web, axis("0", "10"))).toEqual([{ elementId: "sales", missingFromWeb: [], missingFromReference: ["金額(千円)"] }]);
  });

  it("keeps neighboring labels apart when one renderer lets them overlap", () => {
    // A data label over a category of a radar chart. PowerPoint moves the data label aside.
    const web = [item("D", 381.1, 321.9, 9.8), item("5", 384.5, 322.7, 8.1)];
    expect(compareText(web, [item("5", 337, 323.9, 8.1), item("D", 371, 323, 9.8)])).toEqual(matched);
  });

  it("leaves text outside the frame of the chart to the text boxes", () => {
    expect(compareText([...axis("0"), item("title", 210, 60, 40)], axis("0"))).toEqual(matched);
  });
});

it("reads a radical that shares its glyph with a character as the character", () => {
  expect(normalize("⻭⾞ ⻘⾊")).toBe("歯車青色");
  // Part of a character only. No word has it, so it stays a difference.
  expect(normalize("⺡")).toBe("⺡");
});
