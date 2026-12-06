import { applyOperation } from "@ptica/core/engine";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextRun,
  Editor,
  moveBy,
} from "@ptica/extension-office/model";
import { expect, it, vi } from "vitest";
import { measureTableCellHeights } from "./table-measure.ts";
import { deriveTextLayout } from "./text-layout.ts";
import { measureTextBody } from "./text-measure.ts";

vi.mock("./text-measure.ts", () => ({ measureTextBody: vi.fn(() => ({ width: 10000, height: 10000 })) }));
vi.mock("./table-measure.ts", () => ({
  measureTableCellHeights: vi.fn((_deck, table) => Object.fromEntries(table.cells.map((cell: { id: string }) => [cell.id, 1]))),
}));
it("位置だけの変更では本文を計測せず、幅・本文・テーマの変更では計測する", () => {
  const d = createEmptyDeck();
  d.slides.push(
    createSlide("s", [
      createShape("shape", "rect", createFrame(0, 0, 1000000, 1000000), {
        text: createTextBody([createParagraph([createTextRun("本文")])], { autofit: { kind: "resizeShape" } }),
      }),
      createTable("table", createFrame(0, 2000000, 1000000, 1000000), 2, 2),
    ]),
  );
  const before = new Editor(d).deck;
  const run = (op: Parameters<typeof applyOperation>[1]) => {
    vi.clearAllMocks();
    const result = applyOperation(before, op);
    return deriveTextLayout(result.deck, result.changes, { previous: before });
  };
  for (const id of ["shape", "table"]) {
    expect(run(moveBy(before, [id], 5000, 1000)[0]!)).toEqual([]);
    expect(measureTextBody).not.toHaveBeenCalled();
    expect(measureTableCellHeights).not.toHaveBeenCalled();
  }
  run({ type: "setElementProps", elementId: "shape", props: { frame: createFrame(0, 0, 2000000, 1000000) } });
  expect(measureTextBody).toHaveBeenCalled();
  run({ type: "setTextBodyProps", elementId: "shape", props: { wrap: false } });
  expect(measureTextBody).toHaveBeenCalled();
  run({ type: "setDeckProps", props: { theme: structuredClone(before.theme) } });
  expect(measureTextBody).toHaveBeenCalled();
  expect(measureTableCellHeights).toHaveBeenCalled();
});
