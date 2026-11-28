// スライドの検査結果を、文言と直す操作に変える計算。画面に依存しない。
import { expect, it } from "vitest";
import { applyOperation } from "./apply.ts";
import type { ShapeElement } from "./drawing-view.ts";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
} from "./factory.ts";
import { describeSlideIssues, scanSlideIssues } from "./slide-issues.ts";
import { createTable } from "./table.ts";

const text = (s: string) => createTextBody([createParagraph([createTextRun(s)])]);

it("問題の通知は、文字のはみ出しとスライド外を直す操作と一緒に返す", () => {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createTextBox(
        "over",
        createFrame(100000, 100000, 2000000, 300000),
        createTextBody([createParagraph([createTextRun("一")]), createParagraph([createTextRun("二")])]),
      ),
      createShape("outside", "rect", createFrame(-200000, 100000, 500000, 500000)),
      createTable("table", createFrame(100000, 3000000, 2000000, 400000), 1, 1),
    ]),
  );
  // 段落1つにつき高さ 300000 EMU を要する計測。
  const measure = (body: { paragraphs: unknown[] }, width: number) => ({ width, height: body.paragraphs.length * 300000 });
  const issues = describeSlideIssues(deck, "s", {
    measure,
    tableHeights: (table) => Object.fromEntries(table.cells.map((c) => [c.id, 900000])),
    fitTableRows: () => [],
  });
  expect(
    issues.map((i) => [i.issue.code, i.elementId, i.fix?.label]),
    JSON.stringify(issues.map((i) => i.issue)),
  ).toEqual([
    ["outside-slide", "outside", "Move inside slide"],
    ["text-overflow", "over", "Expand frame"],
    ["text-overflow", "table", "Fit row height"],
  ]);
  let fixed = deck;
  for (const op of issues[1]!.fix!.operations(deck)) fixed = applyOperation(fixed, op).deck;
  expect((fixed.slides[0]!.elements[0] as ShapeElement).frame.cy).toBe(600000);
  for (const op of issues[0]!.fix!.operations(fixed)) fixed = applyOperation(fixed, op).deck;
  expect(fixed.slides[0]!.elements[1]!.frame.x).toBe(0);
  // 選択した要素だけを検査できる。1つだけのときは名前を付けない。
  const only = describeSlideIssues(deck, "s", { measure, elementIds: ["over"] });
  expect(only.map((i) => i.message)).toEqual(["text overflows the frame"]);
});

it("分割して検査しても、順序・キー・文言は一括の検査と同じになる", () => {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createTextBox("over", createFrame(0, 0, 500000, 100000), text("一")),
      createTextBox("fine", createFrame(0, 500000, 500000, 900000), text("二")),
      createTable("table", createFrame(100000, 3000000, 2000000, 400000), 1, 1),
      createShape("outside", "rect", createFrame(-200000, 100000, 500000, 500000)),
      createTextBox("over2", createFrame(0, 1500000, 500000, 100000), text("三")),
    ]),
  );
  const options = {
    measure: (_body: unknown, width: number) => ({ width, height: 300000 }),
    tableHeights: (table: { cells: { id: string }[] }) => Object.fromEntries(table.cells.map((c) => [c.id, 900000])),
  };
  const summary = (list: ReturnType<typeof describeSlideIssues>) => list.map((i) => [i.key, i.severity, i.message, i.fix?.label]);
  const scan = scanSlideIssues(deck, "s", options, 2);
  let yields = 0;
  let step = scan.next();
  while (!step.done) {
    yields++;
    step = scan.next();
  }
  expect(yields).toBe(2);
  expect(summary(step.value)).toEqual(summary(describeSlideIssues(deck, "s", options)));
  expect(step.value.map((i) => i.elementId)).toEqual(["outside", "over", "over2", "table"]);
});
