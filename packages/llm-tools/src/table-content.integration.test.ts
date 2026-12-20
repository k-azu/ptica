import { createEmptyDeck, createFrame, createTable, Editor, points } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { toolValue } from "../../../tests/fixtures/tool-results.ts";
import { createDeckTools } from "./index.ts";

const table = {
  type: "addTable",
  slideId: "s",
  id: "table",
  rect: { x: 44, y: 143, width: 873, height: 266 },
  values: [
    ["業務", "回答数", "平均", "削減率"],
    ["課題特定", 69, "52.5 → 37.5分", "28.6%"],
  ],
  columnWidths: [230, 65, 350, 228],
  preset: "header",
  fontSize: 17,
  verticalAlign: "middle",
  insets: { top: 0, bottom: 0, left: 8, right: 8 },
  fontFamily: { kind: "theme", value: "minor" },
  align: "center",
};
function setup(edit: unknown) {
  const editor = new Editor(createEmptyDeck());
  const tools = createDeckTools(editor);
  const result = tools.execute("propose_edits", {
    baseVersion: editor.version,
    label: "標準表",
    edits: [{ type: "addSlide", id: "s" }, edit],
  });
  return { editor, tools, result };
}

it("値・列幅・テーマ書式を一括指定して標準表を提案し、承認・Undo/Redoできる", () => {
  const { editor, tools, result } = setup(table);
  expect(result.isError, result.content).toBe(false);
  const before = editor.deck;
  const id = toolValue(result).proposalId;
  const read = toolValue(tools.execute("read_deck", { includeModel: true, slideId: "s", proposalId: id }));
  const el = read.slide.elements[0];
  expect(el.type).toBe("table");
  expect(el.columns.map((c: { width: number }) => c.width)).toEqual(table.columnWidths.map(points));
  expect(el.cells.map((c: { text: { paragraphs: { inlines: { text: string }[] }[] } }) => c.text.paragraphs[0]!.inlines[0]!.text)).toEqual(
    table.values.flat().map(String),
  );
  for (const cell of el.cells) {
    expect(cell.text).toMatchObject({ anchor: "middle", insets: { top: 0, bottom: 0, left: points(8), right: points(8) } });
    const header = cell.row === 0;
    expect(cell.fill.color).toEqual({ kind: "theme", value: header ? "accent1" : "lt1" });
    expect(cell.text.paragraphs[0]).toMatchObject({
      align: "center",
      endStyle: { size: 1700, bold: header, fonts: { eastAsian: { kind: "theme", value: "minor" } } },
    });
  }
  expect(editor.deck).toBe(before);
  expect(tools.accept(id).ok).toBe(true);
  const accepted = editor.deck;
  editor.undo();
  expect(editor.deck).toEqual(before);
  editor.redo();
  expect(editor.deck).toEqual(accepted);
});

it("既存のrows・columns指定ではCoreと同じ表を作る", () => {
  const frame = createFrame(0, 0, points(200), points(80));
  const { tools, result } = setup({
    type: "addTable",
    slideId: "s",
    id: "table",
    rect: { x: 0, y: 0, width: 200, height: 80 },
    rows: 2,
    columns: 3,
  });
  expect(result.isError, result.content).toBe(false);
  const preview = tools.pending()[0]!.proposal.preview;
  expect(preview!.slides[0]!.elements[0]).toEqual(createTable("table", frame, 2, 3));
});

it("空セル・ゼロ・改行・タブを値として保ち、列幅の丸めを枠に合わせる", () => {
  const { tools, result } = setup({
    type: "addTable",
    slideId: "s",
    id: "table",
    rect: { x: 0, y: 0, width: 100, height: 80 },
    values: [[null, 0, "a\tb\r\nc"]],
    columnWidths: [33.33333, 33.33333, 33.33334],
    preset: "plain",
  });
  expect(result.isError, result.content).toBe(false);
  const el = tools.pending()[0]!.proposal.preview!.slides[0]!.elements[0]!;
  if (el.type !== "table") throw new Error("標準表ではありません");
  expect(el.columns.reduce((sum, c) => sum + c.width, 0)).toBe(el.frame.cx);
  expect(
    el.cells.map((c) => c.text.paragraphs.map((p) => p.inlines.map((i) => (i.type === "text" ? i.text : "\n")).join("")).join("\n")),
  ).toEqual(["", "0", "a\tb\nc"]);
  expect(el.cells.every((c) => !c.text.paragraphs[0]!.endStyle.bold)).toBe(true);
});

it.each([
  { values: undefined },
  { values: [] },
  { values: [["a"], ["b", "c"]] },
  { rows: 3 },
  { columns: 3 },
  { columnWidths: [873] },
  { columnWidths: [230, 65, 350, 229] },
  { columnWidths: [0, 65, 350, 458] },
  { insets: { top: -1 } },
  { fontSize: 0 },
  { verticalAlign: "center" },
])("不正な表指定は提案・文書を残さない: %j", (patch) => {
  const { editor, tools, result } = setup({ ...table, ...patch });
  expect(result.isError).toBe(true);
  expect(tools.pending()).toHaveLength(0);
  expect(editor.deck.slides).toHaveLength(0);
});

it("formats all paragraphs in a rectangular range without changing the header, adjacent cells or values", () => {
  const { tools, result } = setup({
    ...table,
    values: [
      ["Item", "Count"],
      ["Seats", "1,240"],
      ["Tickets", "17\n18"],
    ],
    columnWidths: undefined,
  });
  expect(result.isError, result.content).toBe(false);
  const before = tools.pending()[0]!,
    style = (rowSpan: number) =>
      tools.execute("propose_edits", {
        proposalId: before.id,
        baseVersion: 0,
        label: "Align values",
        edits: [
          {
            type: "setParagraphStyle",
            target: { elementId: "table", cellRange: { row: 1, column: 1, rowSpan, columnSpan: 1 } },
            props: { align: "right" },
          },
        ],
      });
  expect(style(3).isError).toBe(true);
  const response = style(2);
  expect(response.isError, response.content).toBe(false);
  const tableAfter = tools.pending()[0]!.proposal.preview!.slides[0]!.elements[0]!;
  const tableBefore = before.proposal.preview!.slides[0]!.elements[0]!;
  if (tableAfter.type !== "table" || tableBefore.type !== "table") throw new Error("Expected an editable table.");
  for (const [i, cell] of tableAfter.cells.entries()) {
    const original = structuredClone(tableBefore.cells[i]!);
    if (cell.column === 1 && cell.row > 0) for (const p of original.text.paragraphs) p.align = "right";
    expect(cell).toEqual(original);
  }
});

it.each(["plain", "header", "banded"] as const)("applies requested column styles only to data rows of a %s table", (preset) => {
  const { tools, result } = setup({
    ...table,
    preset,
    columnWidths: undefined,
    align: "center",
    values: [
      ["Code", 2026, "Other"],
      ["0017", -1240.056789, "007"],
      ["0042", 0, null],
      ["1234", "001234", 1240],
      ["last", null, ""],
    ],
    columnStyles: [null, { align: "right", groupThousands: true }, null],
  });
  expect(result.isError, result.content).toBe(false);
  const el = tools.pending()[0]!.proposal.preview!.slides[0]!.elements[0]!;
  if (el.type !== "table") throw new Error("Expected a native table.");
  const cells = el.cells.map((c) => ({
    value: c.text.paragraphs[0]!.inlines.map((i) => (i.type === "text" ? i.text : "")).join(""),
    align: c.text.paragraphs[0]!.align,
  }));
  const body = cells.filter((_, i) => i % 3 === 1);
  expect(body.map((c) => c.value)).toEqual([preset === "plain" ? "2,026" : "2026", "-1,240.056789", "0", "001234", ""]);
  expect(body.map((c) => c.align)).toEqual([preset === "plain" ? "right" : "center", "right", "right", "right", "right"]);
  expect(cells[3]).toEqual({ value: "0017", align: "center" });
  expect(cells[11]).toEqual({ value: "1240", align: "center" });
});

it("rejects column styles with the wrong column count without staging a partial table", () => {
  const { result, tools } = setup({ ...table, columnStyles: [{ align: "right" }] });
  expect(result.isError).toBe(true);
  expect(result.content).toContain("columnStyles");
  expect(tools.pending()).toHaveLength(0);
});
