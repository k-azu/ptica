import {
  type Conflict,
  changeTableAxis,
  createEmptyDeck,
  createFrame,
  createGroup,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  duplicateElements,
  duplicateSlide,
  Editor,
  locateElement,
  type MetadataTarget,
  mergeTableCells,
  migrateDeck,
  type Operation,
  resizeTableAxis,
  resolveThemeReferences,
  setPlainText,
  splitTableCell,
  type TableElement,
  validateDeck,
  validateOperations,
} from "@ptica/core/engine";
import { expect, it } from "vitest";

function setup() {
  const deck = createEmptyDeck();
  deck.sections = [{ id: "sec", name: "章", slideIds: ["s", "s2"] }];
  deck.slides.push(
    createSlide("s", [
      createTextBox("text", createFrame(0, 0, 1000000, 500000), createTextBody([])),
      createGroup("group", [createShape("child", "rect", createFrame(0, 0, 1000, 1000))]),
      createTable("table", createFrame(0, 0, 2000000, 1000000), 2, 2),
    ]),
    createSlide("s2"),
  );
  const editor = new Editor(deck);
  const table = () => locateElement(editor.deck, "table")!.element as TableElement;
  return { editor, table };
}
const targets: MetadataTarget[] = [
  { kind: "deck" },
  { kind: "slide", slideId: "s" },
  { kind: "section", sectionId: "sec" },
  { kind: "element", elementId: "text" },
  { kind: "element", elementId: "group" },
  { kind: "element", elementId: "child" },
  { kind: "element", elementId: "table" },
  { kind: "tableRow", elementId: "table", rowId: "table.row0" },
  { kind: "tableColumn", elementId: "table", columnId: "table.col0" },
  { kind: "tableCell", elementId: "table", cellId: "table.r0c0" },
];
const metadata = { "com.example.app": { id: "external-id", tags: ["要確認", null, true, 1] } };
const set = (target: MetadataTarget, value: typeof metadata | null = metadata): Operation => ({
  type: "setMetadata",
  target,
  metadata: value,
});

it.each(targets)("$kind の設定・置換・削除とUndo/Redoを行う", (target) => {
  const { editor } = setup();
  const before = editor.deck;
  expect(editor.transact({ operations: [set(target)] }).ok).toBe(true);
  const after = editor.deck;
  expect(after).not.toEqual(before);
  expect(validateDeck(after)).toEqual([]);
  expect(editor.transact({ operations: [{ type: "setMetadata", target, metadata: { other: false } }] }).ok).toBe(true);
  expect(editor.transact({ operations: [set(target, null)] }).ok).toBe(true);
  expect(editor.deck).toEqual(before);
  expect(editor.undo()?.ok).toBe(true);
  expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(after);
  expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(before);
  expect(editor.redo()?.ok).toBe(true);
  expect(editor.deck).toEqual(after);
});

it("外部入力と独立した値を保持し、空オブジェクト・null値・特殊キーも往復する", () => {
  const { editor } = setup();
  const value = JSON.parse('{"__proto__":{"x":1},"constructor":null,"app":{"nested":[1]}}');
  expect(editor.transact({ operations: [{ type: "setMetadata", target: { kind: "deck" }, metadata: value }] }).ok).toBe(true);
  value.app.nested.push(2);
  expect(editor.deck.metadata).toEqual(JSON.parse('{"__proto__":{"x":1},"constructor":null,"app":{"nested":[1]}}'));
  expect(Object.isFrozen(editor.deck.metadata!.app)).toBe(true);
  expect(editor.transact({ operations: [{ type: "setMetadata", target: { kind: "deck" }, metadata: {} }] }).ok).toBe(true);
  expect(editor.deck.metadata).toEqual({});
});

it("本文・移動・複製でメタデータを保持し、利用側のIDは書き換えない", () => {
  const { editor } = setup();
  expect(editor.transact({ operations: targets.map((target) => set(target)) }).ok).toBe(true);
  expect(editor.transact({ operations: setPlainText(editor.deck, { elementId: "text" }, "本文を変更") }).ok).toBe(true);
  expect(editor.transact({ operations: [{ type: "moveElement", elementId: "text", slideId: "s2", parentId: null, index: 0 }] }).ok).toBe(
    true,
  );
  expect(locateElement(editor.deck, "text")!.element.metadata).toEqual(metadata);
  expect(editor.transact({ operations: duplicateElements(editor.deck, ["table"]) }).ok).toBe(true);
  const copy = editor.deck.slides[0]!.elements.at(-1) as TableElement;
  expect(copy.id).not.toBe("table");
  expect(copy.metadata).toEqual(metadata);
  expect(copy.rows[0]!.metadata).toEqual(metadata);
  expect(copy.columns[0]!.metadata).toEqual(metadata);
  expect(copy.cells[0]!.metadata).toEqual(metadata);
  expect(editor.transact({ operations: duplicateSlide(editor.deck, "s") }).ok).toBe(true);
  expect(editor.deck.slides[1]!.metadata).toEqual(metadata);
  expect(editor.deck.slides[1]!.elements[0]!.metadata).toEqual(metadata);
});

it.each(["row", "column"] as const)("%s の寸法変更・挿入・削除で既存IDに情報を保持する", (axis) => {
  const { editor, table } = setup();
  expect(editor.transact({ operations: targets.map((target) => set(target)) }).ok).toBe(true);
  const key = axis === "row" ? "rows" : "columns";
  const id = table()[key][0]!.id;
  for (const operations of [
    resizeTableAxis(editor.deck, "table", axis, 0, 700000),
    changeTableAxis(editor.deck, "table", axis, 0, "insert"),
  ])
    expect(editor.transact({ operations }).ok).toBe(true);
  expect(table()[key][0]!.metadata).toBeUndefined();
  expect(table()[key].find((item) => item.id === id)!.metadata).toEqual(metadata);
  expect(editor.transact({ operations: changeTableAxis(editor.deck, "table", axis, 0, "delete") }).ok).toBe(true);
  expect(table()[key][0]!.metadata).toEqual(metadata);
  expect(table().cells.find((c) => c.id === "table.r0c0")!.metadata).toEqual(metadata);
});

it("結合は左上の情報を保持し、分割で追加したセルは情報なし、Undoは全セルを復元する", () => {
  const { editor, table } = setup();
  expect(
    editor.transact({
      operations: table().cells.map((cell) => ({
        type: "setMetadata",
        target: { kind: "tableCell", elementId: "table", cellId: cell.id },
        metadata: { app: cell.id },
      })),
    }).ok,
  ).toBe(true);
  const before = editor.deck;
  expect(editor.transact({ operations: mergeTableCells(editor.deck, "table", { row: 0, column: 0, rowSpan: 2, columnSpan: 2 }) }).ok).toBe(
    true,
  );
  expect(table().cells[0]!.metadata).toEqual({ app: "table.r0c0" });
  expect(editor.transact({ operations: splitTableCell(editor.deck, "table", "table.r0c0") }).ok).toBe(true);
  expect(
    table()
      .cells.slice(1)
      .every((c) => c.metadata === undefined),
  ).toBe(true);
  editor.undo();
  editor.undo();
  expect(editor.deck).toEqual(before);
});

it("不存在・種類違いの対象は文書と履歴を変更しない", () => {
  const { editor } = setup();
  const before = editor.deck;
  for (const [target, code] of [
    [{ kind: "slide", slideId: "missing" }, "not-found"],
    [{ kind: "section", sectionId: "missing" }, "not-found"],
    [{ kind: "element", elementId: "missing" }, "not-found"],
    [{ kind: "tableCell", elementId: "text", cellId: "cell" }, "invalid-target"],
    [{ kind: "tableRow", elementId: "table", rowId: "missing" }, "not-found"],
  ] satisfies [MetadataTarget, string][])
    expect(editor.transact({ operations: [set(target)] })).toMatchObject({ ok: false, errors: [{ code }] });
  expect(editor.deck).toBe(before);
  expect(editor.canUndo).toBe(false);
});

it("JSONで保持できない値と循環を検証で拒否する", () => {
  const cycle: Record<string, unknown> = {};
  cycle.self = cycle;
  for (const value of [undefined, () => 1, Symbol("x"), 1n, NaN, Infinity, new Date(), new Map(), cycle, Array(2)]) {
    const op = { type: "setMetadata", target: { kind: "deck" }, metadata: { app: value } };
    expect(validateOperations([op]).map((d) => d.code)).toEqual(["invalid-metadata"]);
    const deck = { ...createEmptyDeck(), metadata: op.metadata };
    expect(validateDeck(deck).map((d) => d.code)).toEqual(["invalid-metadata"]);
  }
});

it("conflicts on metadata of a target that was changed concurrently, and merges metadata of other targets", () => {
  for (const target of targets) {
    const { editor } = setup();
    expect(editor.transact({ operations: [set(target)] }).ok).toBe(true);
    expect(editor.propose({ baseVersion: 0, operations: [set(target, null)] }).conflicts.map((c) => c.code)).toEqual(["concurrent-edit"]);
  }
  // The metadata of an element is part of it, like its text.
  const { editor } = setup();
  expect(editor.transact({ operations: setPlainText(editor.deck, { elementId: "text" }, "編集") }).ok).toBe(true);
  expect(editor.propose({ baseVersion: 0, operations: [set({ kind: "element", elementId: "text" })] }).conflicts.length).toBe(1);
  // A group and its child are different elements, and a slide does not hold its elements' values.
  expect(editor.transact({ operations: [set({ kind: "element", elementId: "child" })] }).ok).toBe(true);
  expect(editor.propose({ baseVersion: 1, operations: [set({ kind: "element", elementId: "group" })] }).preview).not.toBeNull();
  expect(editor.propose({ baseVersion: 1, operations: [set({ kind: "slide", slideId: "s" })] }).preview).not.toBeNull();
});

it("削除・親グループ削除・行列構造・セクション置換との競合を両方向で検出する", () => {
  // The code when the metadata is proposed after the other change. Proposed the other way, the change edits a target whose
  // metadata changed concurrently.
  const cases: [MetadataTarget, Operation, Conflict["code"]][] = [
    [{ kind: "element", elementId: "child" }, { type: "deleteElement", elementId: "group" }, "target-deleted"],
    [{ kind: "slide", slideId: "s" }, { type: "deleteSlide", slideId: "s" }, "target-deleted"],
    [targets[7]!, { type: "deleteTableAxis", elementId: "table", axis: "row", axisId: "table.row0" }, "concurrent-edit"],
    [targets[9]!, { type: "deleteElement", elementId: "table" }, "target-deleted"],
    [targets[2]!, { type: "setDeckProps", props: { sections: null } }, "target-deleted"],
  ];
  for (const [target, other, code] of cases)
    for (const reverse of [false, true]) {
      const { editor } = setup();
      const [committed, proposed] = reverse ? [set(target), other] : [other, set(target)];
      expect(editor.transact({ operations: [committed!] }).ok).toBe(true);
      const conflicts = editor.propose({ baseVersion: 0, operations: [proposed!] }).conflicts;
      expect(conflicts.map((c) => c.code)).toEqual([reverse ? "concurrent-edit" : code]);
    }
});

it("テーマ解決と旧版の変換でもメタデータ内の予約語を解釈しない", () => {
  const deck = createEmptyDeck();
  deck.metadata = { app: { type: "custom", fallback: true, color: { kind: "theme", value: "accent1" } } };
  expect(migrateDeck({ ...deck, schemaVersion: 1 }).metadata).toEqual(deck.metadata);
  expect(resolveThemeReferences(deck, deck.theme).metadata).toEqual(deck.metadata);
});

it("非同期初期化もメタデータを保持し、不正なJSONは拒否する", async () => {
  const { editor } = setup();
  expect(editor.transact({ operations: targets.map((target) => set(target)) }).ok).toBe(true);
  const prepared = await Editor.create(editor.deck, { yieldControl: async () => {} });
  expect(prepared.deck).toEqual(editor.deck);
  const invalid = { ...createEmptyDeck(), metadata: { app: new Date() } };
  await expect(Editor.create(invalid as never, { yieldControl: async () => {} })).rejects.toThrow("invalid-metadata");
});

it("セクションのメタデータとページ移動を同時に行っても所属更新を導出する", () => {
  const { editor } = setup();
  const before = editor.deck;
  const operations: Operation[] = [set({ kind: "section", sectionId: "sec" }), { type: "moveSlide", slideId: "s2", index: 0 }];
  expect(editor.transact({ operations }).ok).toBe(true);
  expect(editor.deck.sections![0]).toMatchObject({ metadata, slideIds: ["s2", "s"] });
  expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(before);
});

it("conflicts between the metadata of a table's rows, columns and cells and a row size, which are parts of the table", () => {
  const resize: Operation = { type: "setTableAxisSize", elementId: "table", axis: "row", axisId: "table.row0", size: 750000 };
  for (const target of targets.slice(7))
    for (const reverse of [false, true]) {
      const { editor } = setup();
      const [first, second] = reverse ? [set(target), resize] : [resize, set(target)];
      expect(editor.transact({ operations: [first!] }).ok).toBe(true);
      const proposal = editor.propose({ baseVersion: 0, operations: [second!] });
      expect(proposal.conflicts.map((c) => c.target)).toEqual(["element:table"]);
    }
});
