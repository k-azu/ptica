import {
  addSlide,
  changeListLevel,
  createDeck,
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  Editor,
  getTextBody,
  mapTextStyle,
  points,
  setParagraphStyle,
  setPlainText,
  setTextStyle,
  upsertSlideMaster,
  withColorAlpha,
} from "@ptica/core/engine";
import { expect, it } from "vitest";

it("文字範囲・本文全体・空セルの書式を区別し、段落境界を越えて変更しない", () => {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createTextBox(
        "t",
        createFrame(0, 0, 3000000, 2000000),
        createTextBody([createParagraph([createTextRun("abc")]), createParagraph([])]),
      ),
      createTable("grid", createFrame(0, 0, 3000000, 2000000)),
    ]),
  );
  const editor = new Editor(deck),
    before = editor.deck;
  expect(editor.transact({ operations: setTextStyle(editor.deck, { elementId: "t", from: 1, to: 2 }, { bold: true }) }).ok).toBe(true);
  expect(getTextBody(editor.deck, "t").paragraphs[0]!.inlines.map((i) => i.style.bold)).toEqual([false, true, false]);
  expect(editor.transact({ operations: setParagraphStyle(editor.deck, { elementId: "t", from: 0, to: 4 }, { align: "right" }) }).ok).toBe(
    true,
  );
  expect(getTextBody(editor.deck, "t").paragraphs.map((p) => p.align)).toEqual(["right", "left"]);
  expect(
    editor.transact({
      operations: setTextStyle(
        editor.deck,
        { elementId: "grid", cellId: "grid.r0c0" },
        { size: 3200, fonts: { latin: { kind: "name", value: "Meiryo UI" }, eastAsian: { kind: "name", value: "メイリオ" } } },
      ),
    }).ok,
  ).toBe(true);
  expect(getTextBody(editor.deck, "grid", "grid.r0c0").paragraphs[0]!.endStyle.size).toBe(3200);
  const after = editor.deck;
  while (editor.canUndo) editor.undo();
  expect(editor.deck).toEqual(before);
  while (editor.canRedo) editor.redo();
  expect(editor.deck).toEqual(after);
});

it("日本語フォントだけを変えても、欧文フォントの混在を維持する", () => {
  const deck = createEmptyDeck();
  const body = createTextBody([
    createParagraph([
      createTextRun("甲", { fonts: { latin: { kind: "name", value: "Arial" }, eastAsian: { kind: "name", value: "游ゴシック" } } }),
      createTextRun("乙", { fonts: { latin: { kind: "name", value: "Calibri" }, eastAsian: { kind: "name", value: "游ゴシック" } } }),
    ]),
  ]);
  deck.slides.push(createSlide("s", [createTextBox("t", createFrame(0, 0, 3000000, 2000000), body)]));
  const editor = new Editor(deck);
  expect(
    editor.transact({
      operations: setTextStyle(editor.deck, { elementId: "t" }, { fonts: { eastAsian: { kind: "name", value: "メイリオ" } } }),
    }).ok,
  ).toBe(true);
  expect(getTextBody(editor.deck, "t").paragraphs[0]!.inlines.map((i) => i.style.fonts.latin.value)).toEqual(["Arial", "Calibri"]);
});

it("箇条書きの選択段落だけを移動し、本文・ぶら下げ・書式を保ってUndo/Redoする", () => {
  const deck = createEmptyDeck();
  const bullet = { kind: "char", char: "•", size: 100000 } as const;
  deck.slides.push(
    createSlide("s", [
      createTextBox(
        "t",
        createFrame(0, 0, points(300), points(200)),
        createTextBody([
          createParagraph([createTextRun("abc", { bold: true })], { bullet, marginLeft: points(24), indent: -points(12) }),
          createParagraph([createTextRun("普通")]),
          createParagraph([createTextRun("末尾")], { bullet }),
        ]),
      ),
    ]),
  );
  const e = new Editor(deck);
  const target = { elementId: "t", from: 0, to: 7 };
  expect(e.transact({ operations: changeListLevel(e.deck, target, 1) }).ok).toBe(true);
  const ps = getTextBody(e.deck, "t").paragraphs;
  expect(ps.map((p) => p.level)).toEqual([1, 0, 0]);
  expect(ps[0]).toEqual({ ...getTextBody(deck, "t").paragraphs[0], level: 1, marginLeft: points(60) });
  const changed = e.deck;
  expect(e.undo()?.ok).toBe(true);
  expect(e.deck).toEqual(deck);
  expect(e.redo()?.ok).toBe(true);
  expect(e.deck).toEqual(changed);
  expect(e.transact({ operations: changeListLevel(e.deck, target, -1) }).ok).toBe(true);
  expect(e.deck).toEqual(deck);
});

it("階層の上下限は変更せず、表セルの番号付き段落にも使える", () => {
  const deck = createEmptyDeck();
  const table = createTable("table", createFrame(0, 0, points(300), points(100)), 1, 2);
  table.cells[0]!.text.paragraphs[0]!.bullet = { kind: "number", scheme: "romanLcPeriod", startAt: 3 };
  deck.slides.push(createSlide("s", [table]));
  const e = new Editor(deck),
    target = { elementId: "table", cellId: table.cells[0]!.id };
  expect(changeListLevel(e.deck, target, -1)).toEqual([]);
  for (let i = 0; i < 8; i++) expect(e.transact({ operations: changeListLevel(e.deck, target, 1) }).ok).toBe(true);
  expect(changeListLevel(e.deck, target, 1)).toEqual([]);
  expect(getTextBody(e.deck, "table", target.cellId).paragraphs[0]).toMatchObject({
    level: 8,
    bullet: { scheme: "romanLcPeriod", startAt: 3 },
  });
  expect(getTextBody(e.deck, "table", table.cells[1]!.id)).toEqual(table.cells[1]!.text);
});

it("レイアウトの階層別書式へ追従し、文字の強調や個別サイズ・位置の差分は維持する", () => {
  const e = new Editor(createDeck());
  const master = structuredClone(e.deck.masters![0]!);
  const source = master.elements.find((el) => el.placeholder?.kind === "body")!;
  if (source.type !== "shape") throw new Error("本文枠がありません");
  source.text!.paragraphs[0]!.bullet = { kind: "char", char: "•", size: 100000 };
  source.text!.paragraphs[1]!.bullet = { kind: "char", char: "○", size: 100000 };
  source.text!.paragraphs[1]!.endStyle.size = 1400;
  source.text!.paragraphs[1]!.indent = -points(10);
  expect(e.transact({ operations: upsertSlideMaster(e.deck, master) }).ok).toBe(true);
  expect(e.transact({ operations: addSlide(e.deck, "s") }).ok).toBe(true);
  const body = e.deck.slides[0]!.elements.find((el) => el.placeholder?.kind === "body")!;
  const target = { elementId: body.id };
  expect(e.transact({ operations: setPlainText(e.deck, { elementId: body.id }, "甲乙") }).ok).toBe(true);
  expect(e.transact({ operations: setTextStyle(e.deck, { ...target, from: 0, to: 1 }, { bold: true, size: 2200 }) }).ok).toBe(true);
  expect(e.transact({ operations: setParagraphStyle(e.deck, target, { marginLeft: points(5) }) }).ok).toBe(true);
  const before = e.deck;
  expect(e.transact({ operations: changeListLevel(e.deck, target, 1) }).ok).toBe(true);
  const p = getTextBody(e.deck, body.id).paragraphs[0]!;
  expect(p).toMatchObject({ level: 1, marginLeft: points(23), indent: -points(10), bullet: { char: "○" }, endStyle: { size: 1400 } });
  expect(p.inlines.map((r) => [r.style.size, r.style.bold])).toEqual([
    [2200, true],
    [1400, false],
  ]);
  const after = e.deck;
  expect(e.undo()?.ok).toBe(true);
  expect(e.deck).toEqual(before);
  expect(e.redo()?.ok).toBe(true);
  expect(e.deck).toEqual(after);
});

it("箇条書きの初回と種類変更でPowerPointの最小幅を設定し、記号位置・明示指定を保つ", () => {
  const deck = createEmptyDeck();
  const paragraphs = [
    createParagraph([createTextRun("新規")]),
    createParagraph([createTextRun("既存余白")], { marginLeft: points(40), indent: -points(12) }),
    createParagraph([createTextRun("既存記号")], { bullet: { kind: "char", char: "●", size: 150000 } }),
  ];
  deck.slides.push(createSlide("s", [createTextBox("t", createFrame(0, 0, points(400), points(200)), createTextBody(paragraphs))]));
  const editor = new Editor(deck),
    before = editor.deck;
  expect(
    editor.transact({
      operations: setParagraphStyle(editor.deck, { elementId: "t" }, { bullet: { kind: "number", scheme: "arabicPeriod", startAt: 1 } }),
    }).ok,
  ).toBe(true);
  expect(getTextBody(editor.deck, "t").paragraphs.map((p) => [p.marginLeft, p.indent])).toEqual([
    [points(27), -points(27)],
    [points(55), -points(27)],
    [points(27), -points(27)],
  ]);
  const after = editor.deck;
  editor.undo();
  expect(editor.deck).toEqual(before);
  editor.redo();
  expect(editor.deck).toEqual(after);
  editor.undo();
  editor.transact({
    operations: setParagraphStyle(
      editor.deck,
      { elementId: "t", from: 0, to: 0 },
      { bullet: { kind: "char", char: "●", size: 100000 }, marginLeft: 0, indent: 0 },
    ),
  });
  expect(getTextBody(editor.deck, "t").paragraphs[0]).toMatchObject({ marginLeft: 0, indent: 0 });
});

it("箇条書きを解除すると本文を記号位置へ戻し、階層・通常段落・明示位置は保つ", () => {
  const deck = createEmptyDeck();
  const paragraphs = [
    createParagraph([createTextRun("通常", { bold: true })]),
    createParagraph([createTextRun("手動")], { marginLeft: points(12), indent: points(3) }),
    createParagraph([]),
  ];
  const table = createTable("grid", createFrame(0, 0, points(400), points(100)), 1, 1);
  deck.slides.push(createSlide("s", [createTextBox("t", createFrame(0, 0, points(400), points(200)), createTextBody(paragraphs)), table]));
  const editor = new Editor(deck);
  const targets = [
    { elementId: "t", from: 0, to: 2 },
    { elementId: "grid", cellId: table.cells[0]!.id },
  ];
  for (const bullet of [
    { kind: "char", char: "●", size: 100000 },
    { kind: "number", scheme: "arabicPeriod", startAt: 1 },
  ] as const) {
    for (const target of targets) {
      const original = getTextBody(editor.deck, target.elementId, target.cellId).paragraphs[0]!;
      expect(editor.transact({ operations: setParagraphStyle(editor.deck, target, { bullet }) }).ok).toBe(true);
      editor.transact({ operations: setParagraphStyle(editor.deck, target, { marginLeft: points(70), indent: -points(64), level: 2 }) });
      const before = editor.deck;
      expect(editor.transact({ operations: setParagraphStyle(editor.deck, target, { bullet: { kind: "none" } }) }).ok).toBe(true);
      expect(getTextBody(editor.deck, target.elementId, target.cellId).paragraphs[0]).toEqual({
        ...original,
        marginLeft: points(6),
        indent: 0,
        level: 2,
      });
      const after = editor.deck;
      editor.undo();
      expect(editor.deck).toEqual(before);
      editor.redo();
      expect(editor.deck).toEqual(after);
    }
  }
  editor.transact({ operations: setParagraphStyle(editor.deck, { elementId: "t" }, { bullet: { kind: "none" } }) });
  expect(getTextBody(editor.deck, "t").paragraphs[1]).toEqual(paragraphs[1]);
  editor.transact({ operations: setParagraphStyle(editor.deck, targets[0]!, { bullet: { kind: "char", char: "•", size: 100000 } }) });
  editor.transact({
    operations: setParagraphStyle(editor.deck, targets[0]!, {
      bullet: { kind: "none" },
      marginLeft: points(9),
      indent: points(2),
      level: 1,
    }),
  });
  expect(getTextBody(editor.deck, "t").paragraphs[0]).toMatchObject({ marginLeft: points(9), indent: points(2), level: 1 });
});

it("changes each run of a range from its own format, and without a range the ends of the paragraphs too", () => {
  const red = { kind: "rgb", value: "FF0000" } as const,
    blue = { kind: "rgb", value: "0000FF" } as const;
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createTextBox(
        "t",
        createFrame(0, 0, 100, 100),
        createTextBody([createParagraph([createTextRun("赤赤", { color: red }), createTextRun("青青", { color: blue })])]),
      ),
    ]),
  );
  const colors = (editor: Editor) =>
    getTextBody(editor.deck, "t").paragraphs[0]!.inlines.map((inline) => (inline.type === "text" ? [inline.text, inline.style.color] : []));
  const partial = new Editor(deck);
  expect(
    partial.transact({
      operations: mapTextStyle(deck, { elementId: "t", from: 1, to: 3 }, ({ color }) => ({ color: withColorAlpha(color, 50000) })),
    }).ok,
  ).toBe(true);
  expect(colors(partial)).toEqual([
    ["赤", red],
    ["赤", { ...red, alpha: 50000 }],
    ["青", { ...blue, alpha: 50000 }],
    ["青", blue],
  ]);
  const whole = new Editor(deck);
  expect(
    whole.transact({ operations: mapTextStyle(deck, { elementId: "t" }, ({ color }) => ({ color: withColorAlpha(color, 25000) })) }).ok,
  ).toBe(true);
  expect(colors(whole)).toEqual([
    ["赤赤", { ...red, alpha: 25000 }],
    ["青青", { ...blue, alpha: 25000 }],
  ]);
  expect(getTextBody(whole.deck, "t").paragraphs[0]!.endStyle.color.alpha).toBe(25000);
});

it.each([
  [1200, "char", 13.5],
  [1800, "char", 22.5],
  [2400, "char", 27],
  [3600, "char", 45],
  [1200, "number", 18],
  [1800, "number", 27],
  [2400, "number", 36],
  [3600, "number", 58.5],
] as const)("通常のテキストボックスで%d・%sの標準位置%fptを設定し、全階層でUndo/Redoする", (size, kind, expected) => {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createTextBox("t", createFrame(0, 0, points(600), points(400)), createTextBody([createParagraph([createTextRun("本文", { size })])])),
    ]),
  );
  const editor = new Editor(deck);
  const bullet = kind === "char" ? ({ kind, char: "•", size: 100000 } as const) : ({ kind, scheme: "arabicPeriod", startAt: 1 } as const);
  expect(editor.transact({ operations: setParagraphStyle(editor.deck, { elementId: "t" }, { bullet }) }).ok).toBe(true);
  for (let level = 0; level < 9; level++) {
    const p = getTextBody(editor.deck, "t").paragraphs[0]!;
    expect([p.level, p.marginLeft, p.indent]).toEqual([level, points(expected + level * 36), -points(expected)]);
    if (level < 8) editor.transact({ operations: changeListLevel(editor.deck, { elementId: "t" }, 1) });
  }
  const after = editor.deck;
  while (editor.canUndo) editor.undo();
  expect(editor.deck).toEqual(deck);
  while (editor.canRedo) editor.redo();
  expect(editor.deck).toEqual(after);
});

it("混在する文字サイズは各段落の先頭から初期幅を決め、種類の変更で幅を狭めない", () => {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createTextBox(
        "t",
        createFrame(0, 0, points(600), points(400)),
        createTextBody([
          createParagraph([createTextRun("small", { size: 1200 }), createTextRun("LARGE", { size: 3600 })]),
          createParagraph([createTextRun("LARGE", { size: 3600 })]),
        ]),
      ),
    ]),
  );
  const editor = new Editor(deck);
  const char = { kind: "char", char: "•", size: 100000 } as const;
  editor.transact({ operations: setParagraphStyle(editor.deck, { elementId: "t" }, { bullet: char }) });
  expect(getTextBody(editor.deck, "t").paragraphs.map((p) => [p.marginLeft, p.indent])).toEqual([
    [points(13.5), -points(13.5)],
    [points(45), -points(45)],
  ]);
  editor.transact({
    operations: setParagraphStyle(editor.deck, { elementId: "t" }, { bullet: { kind: "number", scheme: "arabicPeriod", startAt: 1 } }),
  });
  editor.transact({ operations: setParagraphStyle(editor.deck, { elementId: "t" }, { bullet: char }) });
  expect(getTextBody(editor.deck, "t").paragraphs.map((p) => [p.marginLeft, p.indent])).toEqual([
    [points(18), -points(18)],
    [points(58.5), -points(58.5)],
  ]);
});
