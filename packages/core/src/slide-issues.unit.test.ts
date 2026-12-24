// What the check of a slide finds, as messages and as edits that correct it, without a screen.
import { expect, it } from "vitest";
import { applyOperation } from "./apply.ts";
import type { ShapeElement, TextBody } from "./drawing-view.ts";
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
import { resolvedTextBody } from "./text-fit.ts";

const text = (s: string) => createTextBody([createParagraph([createTextRun(s)])]);

it("describes texts that overflow and elements outside the slide with the edits that correct them", () => {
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
  // Each paragraph needs a height of 300000 EMU.
  const measure = (body: { paragraphs: unknown[] }, width: number) => ({ width, height: body.paragraphs.length * 300000 });
  const issues = describeSlideIssues(deck, "s", {
    measure,
    tableHeights: (table) => Object.fromEntries(table.cells.map((c) => [c.id, 900000])),
    fitTableRows: () => [],
  });
  expect(
    issues.map((i) => [i.issue.code, i.elementId, ...i.fixes.map(({ label }) => label)]),
    JSON.stringify(issues.map((i) => i.issue)),
  ).toEqual([
    ["outside-slide", "outside", "Move inside slide"],
    ["text-overflow", "over", "Expand frame", "Shrink text"],
    ["text-overflow", "table", "Fit row height"],
  ]);
  let fixed = deck;
  for (const op of issues[1]!.fixes[0]!.operations(deck)) fixed = applyOperation(fixed, op).deck;
  expect((fixed.slides[0]!.elements[0] as ShapeElement).frame.cy).toBe(600000);
  for (const op of issues[0]!.fixes[0]!.operations(fixed)) fixed = applyOperation(fixed, op).deck;
  expect(fixed.slides[0]!.elements[1]!.frame.x).toBe(0);
  // The check of chosen elements alone. One alone needs no name.
  const only = describeSlideIssues(deck, "s", { measure, elementIds: ["over"] });
  expect(only.map((i) => i.message)).toEqual(["text overflows the frame"]);
});

it.each(["none", "resizeShape"] as const)("shrinks a text once and keeps the setting %s", (kind) => {
  const deck = createEmptyDeck();
  const box = createTextBox("over", createFrame(0, 0, 2000000, 200000), text("一"));
  deck.slides.push(createSlide("s", [{ ...box, text: { ...box.text!, autofit: { kind } } }]));
  // The height follows the size of the text: 18 pt needs 360000 EMU.
  const measure = (body: TextBody, width: number) => ({
    width,
    height: resolvedTextBody(body).paragraphs[0]!.inlines[0]!.style.size * 200,
  });
  const [issue] = describeSlideIssues(deck, "s", { measure });
  const shrink = issue!.fixes.find(({ code }) => code === "shrink-text")!;
  let fixed = deck;
  for (const op of shrink.operations(deck)) fixed = applyOperation(fixed, op).deck;
  const shape = fixed.slides[0]!.elements[0] as ShapeElement;
  expect(shape.frame).toEqual(box.frame);
  expect(shape.text!.autofit).toEqual({ kind });
  expect(shape.text!.paragraphs[0]!.inlines[0]!.style.size).toBe(1000);
  expect(describeSlideIssues(fixed, "s", { measure })).toEqual([]);
});

it("offers to expand a frame alone when its text is as small as it gets already", () => {
  const deck = createEmptyDeck();
  const box = createTextBox("over", createFrame(0, 0, 2000000, 200000), text("一"));
  deck.slides.push(createSlide("s", [{ ...box, text: { ...box.text!, autofit: { kind: "shrinkText" } } }]));
  const [issue] = describeSlideIssues(deck, "s", { measure: (_, width) => ({ width, height: 400000 }) });
  expect(issue!.fixes.map(({ code }) => code)).toEqual(["expand-frame"]);
});

it("finds the same in parts as in one go", () => {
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
  const summary = (list: ReturnType<typeof describeSlideIssues>) =>
    list.map((i) => [i.key, i.severity, i.message, ...i.fixes.map(({ label }) => label)]);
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
