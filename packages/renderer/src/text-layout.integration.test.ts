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
  type Operation,
  upsertSlideMaster,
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
  const fonts = { ...before.theme.fonts, minor: { latin: "Courier New", eastAsian: "Courier New" } };
  expect(run({ type: "setDeckProps", props: { theme: { ...before.theme, fonts } } }).measured).toBe(true);
  if (element.type === "shape")
    expect(run({ type: "setTextBodyProps", elementId: element.id, props: { wrap: false } }).measured).toBe(true);
});

it("measures only the text that follows a layout, and all text when a master gets another theme", () => {
  const box = (id: string) =>
    createShape(id, "rect", createFrame(0, 0, 1000000, 1000000), {
      text: createTextBody([createParagraph([createTextRun(id)])], { autofit: { kind: "resizeShape" } }),
    });
  const d = createEmptyDeck();
  const background = { kind: "none" } as const;
  const placeholder = { kind: "body" } as const;
  d.masters = [{ id: "m", name: "M", background, elements: [], theme: d.theme }];
  d.masterLayouts = [{ id: "l", masterId: "m", name: "L", background, elements: [{ ...box("source"), placeholder }] }];
  d.slides.push({
    ...createSlide("a", [{ ...box("follows"), placeholder: { ...placeholder, sourceId: "source" } }, box("own")]),
    masterLayoutId: "l",
  });
  d.slides.push(createSlide("b", [box("other")]));
  const editor = new Editor(d);
  const document = new Window().document as unknown as Document;
  const measured = (operations: Operation[]) => {
    const previous = editor.deck;
    const createElement = vi.spyOn(document, "createElement");
    const result = editor.transact({ operations });
    if (!result.ok) throw new Error(JSON.stringify(result.errors));
    deriveTextLayout(editor.deck, result.changes, { previous, document });
    const { length } = createElement.mock.calls;
    createElement.mockRestore();
    return length;
  };
  const wider = (cx: number): Operation[] => [
    { type: "setElementProps", elementId: "source", props: { frame: createFrame(0, 0, cx, 1000000) } },
  ];
  const own = (cx: number): Operation[] => [
    { type: "setElementProps", elementId: "own", props: { frame: createFrame(0, 0, cx, 1000000) } },
  ];
  // The first text also prepares the document.
  measured(own(3000000));
  const one = measured(own(4000000));
  expect(one).toBeGreaterThan(0);
  // The box on the layout and the one that follows it.
  expect(measured(wider(2000000))).toBe(2 * one);
  expect(measured([{ type: "setElementProps", elementId: "source", props: { frame: { ...createFrame(5, 5, 2000000, 1000000) } } }])).toBe(
    0,
  );
  const theme = { ...editor.deck.theme, fonts: { ...editor.deck.theme.fonts, minor: { latin: "Courier New", eastAsian: "Courier New" } } };
  expect(measured(upsertSlideMaster(editor.deck, { ...editor.deck.masters![0]!, theme }))).toBe(3 * one);
});
