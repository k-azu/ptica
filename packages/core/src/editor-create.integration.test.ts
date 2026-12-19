import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createImage,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  type Deck,
  Editor,
  validateDeck,
} from "@ptica/core/app-api";
import { expect, it } from "vitest";

// Collects TypeBox schema errors for many invalid documents.
// It takes over a second in a full run, so give it room under concurrent load.
const HEAVY_TEST_TIMEOUT = 15_000;

function sample() {
  const deck = createEmptyDeck();
  for (let i = 0; i < 20; i++)
    deck.slides.push(
      createSlide(`s${i}`, [
        createTextBox(
          `t${i}`,
          createFrame(0, 0, 1000, 1000),
          createTextBody([createParagraph([createTextRun("前"), createTextRun("後")])]),
        ),
        createGroup(`g${i}`, [createShape(`c${i}`, "rect", createFrame(0, 0, 1000, 1000))]),
      ]),
    );
  return deck;
}

it("分割初期化は同期初期化と同じ正規化・独立性・凍結・Undo/Redoを保つ", async () => {
  const input = sample(),
    before = structuredClone(input);
  let turns = 0;
  const editor = await Editor.create(input, {
    yieldControl: async () => {
      turns++;
    },
    historyLimit: 1,
  });
  expect(turns).toBeGreaterThan(3);
  expect(editor.deck).toEqual(new Editor(input).deck);
  expect(new Editor(editor.deck).deck).not.toBe(editor.deck);
  expect(input).toEqual(before);
  expect(Object.isFrozen(input.slides[0])).toBe(false);
  const snapshot = editor.deck;
  input.slides[0]!.notes = "外部変更";
  expect(snapshot.slides[0]!.notes).toBe("");
  expect(() => {
    snapshot.slides[0]!.elements[0]!.frame.x = 1;
  }).toThrow(TypeError);
  expect(editor.version).toBe(0);
  expect(editor.canUndo).toBe(false);
  expect(
    editor.transact({
      operations: [{ type: "replaceText", elementId: "t0", from: 0, to: 2, paragraphs: [createParagraph([createTextRun("編集")])] }],
    }).ok,
  ).toBe(true);
  const edited = editor.deck;
  expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(snapshot);
  expect(editor.redo()?.ok).toBe(true);
  expect(editor.deck).toEqual(edited);
  expect(editor.transact({ operations: [{ type: "setSlideProps", slideId: "s0", props: { notes: "次" } }] }).ok).toBe(true);
  expect(editor.undo()?.ok).toBe(true);
  expect(editor.undo()).toBeNull();
});

it("ヘッダー・スライドのスキーマとスライドをまたぐ意味の制約を省略しない", { timeout: HEAVY_TEST_TIMEOUT }, async () => {
  const cases: [unknown, string][] = [
    [null, "schema"],
    [{ ...sample(), extra: true }, "schema"],
    [{ ...sample(), slides: {} }, "schema"],
  ];
  const broken = sample();
  broken.slides[10]!.elements[0]!.frame.cx = -1;
  cases.push([broken, "schema"]);
  const nested = sample();
  const nestedGroup = nested.slides[0]!.elements[1]!;
  if (nestedGroup.type === "group") Object.assign(nestedGroup.children[0]!, { unknown: true });
  cases.push([nested, "schema"]);
  const duplicate = sample();
  duplicate.slides[10]!.elements[1]!.id = "t0";
  cases.push([duplicate, "duplicate-id"]);
  const extra = sample();
  Object.assign(extra.slides[0]!, { unknown: true });
  cases.push([extra, "schema"]);
  const missing = sample();
  missing.slides[19]!.elements.push(createImage("image", "missing", createFrame(0, 0, 1000, 1000)));
  cases.push([missing, "missing-asset"]);
  const emptyGroup = sample();
  const group = emptyGroup.slides[0]!.elements[1]!;
  if (group.type === "group") group.children = [];
  cases.push([emptyGroup, "schema"]);
  const unknownElement = sample();
  Object.assign(unknownElement.slides[0]!.elements[0]!, { type: "unknown" });
  cases.push([unknownElement, "schema"]);
  for (const [input, code] of cases) {
    const message = new RegExp(`^Invalid document: (.+, )?${code}(,|$)`);
    expect(() => new Editor(input as Deck)).toThrow(message);
    await expect(Editor.create(input as Deck, { yieldControl: async () => {} })).rejects.toThrow(message);
  }
});

it("分割初期化でも自動配置の構造と参照を検証し、文字の縮小率を保持する", async () => {
  const input = sample();
  input.slides[0]!.layout = { type: "rows", gap: 0, padding: 0, children: [{ type: "element", elementId: "t0" }] };
  const shape = input.slides[0]!.elements[0]!;
  if (shape.type !== "shape" || !shape.text) throw new Error("本文がありません");
  shape.text.autofit = { kind: "shrinkText", fontScale: 80000 };
  const editor = await Editor.create(input, { yieldControl: async () => {} });
  expect(editor.deck).toEqual(new Editor(input).deck);
  expect(editor.deck.slides[0]!.layout).toEqual(input.slides[0]!.layout);
  for (const [layout, code] of [
    [{ type: "element", elementId: "missing" }, "invalid-layout"],
    [
      {
        type: "rows",
        gap: 0,
        padding: 0,
        children: [
          { type: "element", elementId: "t0" },
          { type: "element", elementId: "t0" },
        ],
      },
      "invalid-layout",
    ],
    [{ type: "element", elementId: "t0", x: 1 }, "invalid-layout"],
    [{ type: "unknown" }, "schema"],
  ] as const) {
    const broken = structuredClone(input);
    Object.assign(broken.slides[0]!, { layout });
    const message = new RegExp(`^Invalid document: (.+, )?${code}(,|$)`);
    expect(() => new Editor(broken)).toThrow(message);
    await expect(Editor.create(broken, { yieldControl: async () => {} })).rejects.toThrow(message);
  }
});

it("要素が循環した入力は処理を続けず失敗する", async () => {
  const input = sample();
  const group = input.slides[0]!.elements[1]!;
  if (group.type === "group") group.children.push(group);
  await expect(Editor.create(input, { yieldControl: async () => {} })).rejects.toThrow(/cyclic/);
});

it("意味の警告だけなら同期初期化と同様に編集を開始できる", async () => {
  const input = sample();
  input.slides[0]!.elements[0]!.role = "title";
  input.slides[0]!.elements[1]!.role = "title";
  expect(validateDeck(input)).toMatchObject([{ severity: "warning", code: "multiple-titles" }]);
  const editor = await Editor.create(input, { yieldControl: async () => {} });
  expect(editor.deck).toEqual(new Editor(input).deck);
});

it("各待機地点のキャンセルで未完成Editorを返さず入力と既存文書を保つ", async () => {
  let total = 0;
  await Editor.create(sample(), {
    yieldControl: async () => {
      total++;
    },
  });
  const current = new Editor(sample()),
    original = current.deck;
  for (let stop = 1; stop <= total; stop++) {
    const input = sample(),
      before = structuredClone(input);
    let turns = 0;
    const canceled = new Error("キャンセル");
    await expect(
      Editor.create(input, {
        yieldControl: async () => {
          if (++turns === stop) throw canceled;
        },
      }),
    ).rejects.toBe(canceled);
    expect(input).toEqual(before);
    expect(Object.isFrozen(input.slides[0])).toBe(false);
    expect(current.deck).toBe(original);
  }
});

it("同時に初期化しても文書が混ざらない", async () => {
  const a = sample(),
    b = createEmptyDeck();
  const [first, second] = await Promise.all([
    Editor.create(a, { yieldControl: async () => {} }),
    Editor.create(b, { yieldControl: async () => {} }),
  ]);
  expect(first.deck).toEqual(new Editor(a).deck);
  expect(second.deck).toEqual(new Editor(b).deck);
  expect(first.deck).not.toBe(second.deck);
});

it("表も同期初期化と同じ正規化・検証を行い、導出操作を維持する", async () => {
  const deck = createEmptyDeck();
  const table = createTable("table", createFrame(0, 0, 2000000, 1000000), 2, 2);
  table.cells[0]!.text = createTextBody([createParagraph([createTextRun("前"), createTextRun("後")])]);
  deck.slides.push(createSlide("s", [createGroup("g", [table])]));
  let derived = 0;
  const editor = await Editor.create(deck, {
    yieldControl: async () => {},
    deriveOperations: () => {
      derived++;
      return [];
    },
  });
  expect(editor.deck).toEqual(new Editor(deck).deck);
  expect(
    editor.transact({
      operations: [
        {
          type: "replaceText",
          elementId: table.id,
          cellId: table.cells[0]!.id,
          from: 0,
          to: 2,
          paragraphs: [createParagraph([createTextRun("編集")])],
        },
      ],
    }).ok,
  ).toBe(true);
  expect(derived).toBe(1);
  expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(new Editor(deck).deck);
  expect(editor.redo()?.ok).toBe(true);
  for (const [mutate, code] of [
    [
      (t: typeof table) => {
        t.cells[1]!.id = t.cells[0]!.id;
      },
      "duplicate-id",
    ],
    [
      (t: typeof table) => {
        t.cells[0]!.columnSpan = 2;
      },
      "invalid-table-grid",
    ],
    [
      (t: typeof table) => {
        t.columns[0]!.width++;
      },
      "invalid-table-size",
    ],
    [
      (t: typeof table) => {
        t.frame.rot = 60000;
      },
      "invalid-table-transform",
    ],
    [
      (t: typeof table) => {
        t.cells[0]!.text.paragraphs[0]!.endStyle.size = -1;
      },
      "schema",
    ],
  ] as const) {
    const broken = structuredClone(deck),
      group = broken.slides[0]!.elements[0]!;
    if (group.type !== "group" || group.children[0]?.type !== "table") throw new Error("Table not found.");
    mutate(group.children[0]);
    const message = new RegExp(`^Invalid document: (.+, )?${code}(,|$)`);
    expect(() => new Editor(broken)).toThrow(message);
    await expect(Editor.create(broken, { yieldControl: async () => {} })).rejects.toThrow(message);
  }
});

it("外部の浅い凍結値もコピーしてから深く凍結し、入力との独立性を保つ", async () => {
  const input = sample();
  const source = input.slides[0]!.elements[0]!;
  if (source.type !== "shape" || !source.text) throw new Error("本文がありません");
  Object.freeze(input);
  Object.freeze(source.text);
  for (const editor of [new Editor(input), await Editor.create(input, { yieldControl: async () => {} })]) {
    const shape = editor.deck.slides[0]!.elements[0]!;
    if (shape.type !== "shape" || !shape.text) throw new Error("本文がありません");
    expect(Object.isFrozen(shape.frame)).toBe(true);
    expect(Object.isFrozen(shape.text.paragraphs[0]!.inlines[0]!.style.fonts)).toBe(true);
    expect(Object.isFrozen(source.text.paragraphs)).toBe(false);
    const paragraphs = [createParagraph([createTextRun("浅く凍結した操作")])];
    Object.freeze(paragraphs);
    const result = editor.transact({ operations: [{ type: "replaceText", elementId: source.id, from: 0, to: 2, paragraphs }] });
    expect(result.ok).toBe(true);
    paragraphs[0]!.inlines[0]!.style.size = 9999;
    const current = editor.deck.slides[0]!.elements[0]!;
    if (current.type !== "shape" || !current.text) throw new Error("本文がありません");
    expect(current.text.paragraphs[0]!.inlines[0]!.style.size).not.toBe(9999);
    expect(Object.isFrozen(current.text.paragraphs[0]!.inlines[0]!.style)).toBe(true);
    expect(editor.undo()?.ok).toBe(true);
    expect(editor.redo()?.ok).toBe(true);
  }
});
