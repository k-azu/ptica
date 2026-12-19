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
import { Window } from "happy-dom";
import { expect, it, vi } from "vitest";
import { deriveTextLayout } from "./text-layout.ts";

it.each([
  [
    "a shape",
    createShape("shape", "rect", createFrame(0, 0, 1000000, 1000000), {
      text: createTextBody([createParagraph([createTextRun("本文")])], { autofit: { kind: "resizeShape" } }),
    }),
  ],
  ["a table", createTable("table", createFrame(0, 2000000, 1000000, 1000000), 2, 2)],
])("measures the text of %s after a width, text or theme change but not after a move", (_, element) => {
  const d = createEmptyDeck();
  d.slides.push(createSlide("s", [element]));
  const before = new Editor(d).deck;
  // Text is measured in the document the host supplies, so its createElement calls show whether measurement ran.
  const document = new Window().document as unknown as Document;
  const createElement = vi.spyOn(document, "createElement");
  const run = (op: Parameters<typeof applyOperation>[1]) => {
    createElement.mockClear();
    const result = applyOperation(before, op);
    const operations = deriveTextLayout(result.deck, result.changes, { previous: before, document });
    return { operations, measured: createElement.mock.calls.length > 0 };
  };
  expect(run(moveBy(before, [element.id], 5000, 1000)[0]!)).toEqual({ operations: [], measured: false });
  expect(run({ type: "setElementProps", elementId: element.id, props: { frame: { ...element.frame, cx: 2000000 } } }).measured).toBe(true);
  expect(run({ type: "setDeckProps", props: { theme: structuredClone(before.theme) } }).measured).toBe(true);
  if (element.type === "shape")
    expect(run({ type: "setTextBodyProps", elementId: element.id, props: { wrap: false } }).measured).toBe(true);
});
