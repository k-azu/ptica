import { createChart } from "@ptica/extension-chart";
import { createSlideSdk } from "@ptica/sdk";
import { expect, it } from "vitest";
import { officeExtension } from "./index.ts";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextRun,
  type Operation,
} from "./model.ts";
import { validation } from "./validation.ts";

const reuse = officeExtension.drawing.diagnosticReuse;
/** The Office extension without the declaration that lets the editor check only the changed slides. */
const { model: _model, ...withoutModel } = reuse;
const wholeDocument = { ...officeExtension, drawing: { ...officeExtension.drawing, diagnosticReuse: withoutModel } };

function view() {
  const deck = createEmptyDeck();
  const text = (value: string) => createTextBody([createParagraph([createTextRun(value)])]);
  const shape = (id: string, x: number, geometry = "rect") => {
    const el = createShape(id, geometry as "rect", createFrame(x, 0, 1000000, 500000));
    el.text = text(id);
    return el;
  };
  const line = createShape("b-line", "line", createFrame(0, 600000, 1000000, 0));
  // A line cannot display text, so this slide carries a warning while other slides are edited.
  line.text = text("label");
  const titles = [shape("c-1", 0), shape("c-2", 1200000)].map((el) => ({ ...el, role: "title" as const }));
  deck.slides.push(
    createSlide("a", [shape("a-1", 0), shape("a-2", 1200000)]),
    createSlide("b", [shape("b-arrow", 0, "circularArrow"), line]),
    createSlide("c", titles),
  );
  return deck;
}

it("checks and resolves only the changed slides of the drawing view, with the results of the whole view", () => {
  // Count whole-document schema checks of the drawing view to see which edits validate the whole view, and resolved
  // slides to see which slides each edit resolves.
  let wholeChecks = 0;
  let resolvedSlides = 0;
  const counted = {
    ...validation,
    checks: {
      ...validation.checks,
      deck: (value: unknown) => {
        wholeChecks++;
        return validation.checks.deck!(value);
      },
    },
  };
  const resolve: typeof reuse.resolve = (deck) => {
    resolvedSlides += deck.slides.length;
    return reuse.resolve(deck);
  };
  const incremental = createSlideSdk({
    ...officeExtension,
    drawing: { ...officeExtension.drawing, resolve, diagnosticReuse: { ...reuse, resolve, model: counted } },
  });
  const whole = createSlideSdk(wholeDocument);
  const document = incremental.storeDocument(view());
  const a = incremental.createEditor(document);
  const b = whole.createEditor(document);
  const frame = (x: number) => createFrame(x, 100000, 1000000, 500000);
  const move = (elementId: string, x: number): Operation => ({ type: "setElementProps", elementId, props: { frame: frame(x) } });
  // Each step, whether it must validate the whole view (reordering, inserting and deleting reach beyond the slide), and
  // the number of slides it changes. Proposing and committing resolve each changed slide at most once.
  const steps: [Operation[], boolean, number][] = [
    [[move("a-1", 100000)], false, 1],
    // The Office shape resolves to a new object on every resolve; an unchanged slide must still be reused.
    [[move("b-arrow", 300000)], false, 1],
    // Two titles on the changed slide add a warning there, and the warnings of the other slides stay.
    [[{ type: "setElementProps", elementId: "a-1", props: { role: "title" } }], false, 1],
    [[{ type: "setElementProps", elementId: "a-2", props: { role: "title" } }], false, 1],
    [[{ type: "replaceText", elementId: "a-2", from: 0, to: 1, paragraphs: [createParagraph([createTextRun("x")])] }], false, 1],
    [[{ type: "setElementProps", elementId: "a-2", props: { role: "body" } }], false, 1],
    [[{ type: "moveSlide", slideId: "c", index: 0 }], true, 0],
    [[move("b-arrow", 500000)], false, 1],
    [[{ type: "insertSlide", index: 1, slide: createSlide("d") }], true, 1],
    [[{ type: "deleteElement", elementId: "b-line" }], true, 1],
    [[move("a-1", 700000)], false, 1],
  ];
  for (const [operations, validatesWhole, changedSlides] of steps) {
    const before = wholeChecks;
    const resolvedBefore = resolvedSlides;
    const proposal = (editor: typeof a) => editor.propose({ baseVersion: editor.version, operations });
    expect(proposal(a)).toEqual(proposal(b));
    const result = a.transact({ operations });
    expect(result).toEqual(b.transact({ operations }));
    expect(result.ok, JSON.stringify(result)).toBe(true);
    expect(a.deck).toEqual(b.deck);
    expect(wholeChecks > before, JSON.stringify(operations)).toBe(validatesWhole);
    expect(a.drawingDeck()).toEqual(b.drawingDeck());
    expect(resolvedSlides - resolvedBefore, JSON.stringify(operations)).toBeLessThanOrEqual(2 * changedSlides);
  }
  // The last version still reports the warning of the unchanged slide, as validating the whole view does.
  expect(a.transact({ operations: [move("a-2", 900000)] })).toMatchObject({
    ok: true,
    diagnostics: [{ severity: "warning", code: "multiple-titles", path: ["slides", 0] }],
  });
});

it("checks only the changed slides of an edit after undo and redo", () => {
  let wholeChecks = 0;
  const counted = {
    ...validation,
    checks: {
      ...validation.checks,
      deck: (value: unknown) => {
        wholeChecks++;
        return validation.checks.deck!(value);
      },
    },
  };
  const sdk = createSlideSdk({
    ...officeExtension,
    drawing: { ...officeExtension.drawing, diagnosticReuse: { ...reuse, model: counted } },
  });
  const editor = sdk.createEditor(sdk.storeDocument(view()));
  const whole = createSlideSdk(wholeDocument).createEditor(editor.deck);
  const move = (x: number): Operation[] => [
    { type: "setElementProps", elementId: "a-1", props: { frame: createFrame(x, 0, 1000000, 500000) } },
  ];
  for (const e of [editor, whole]) {
    expect(e.transact({ operations: move(100000) }).ok).toBe(true);
    expect(e.transact({ operations: [{ type: "moveSlide", slideId: "c", index: 0 }] }).ok).toBe(true);
  }
  // Undoing the reordering validates the whole view, as the reordering did; undoing and redoing the move does not.
  const reordered = wholeChecks;
  for (const e of [editor, whole]) e.undo();
  expect(wholeChecks).toBe(reordered + 1);
  for (const e of [editor, whole]) {
    e.undo();
    e.redo();
  }
  const before = wholeChecks;
  expect(before).toBe(reordered + 1);
  // A drag proposes an edit on every move from the same version; none of them may validate the whole view.
  for (const x of [200000, 300000, 400000]) {
    const proposal = editor.propose({ baseVersion: editor.version, operations: move(x) });
    expect(proposal).toEqual(whole.propose({ baseVersion: whole.version, operations: move(x) }));
  }
  expect(editor.transact({ operations: move(500000) })).toEqual(whole.transact({ operations: move(500000) }));
  expect(wholeChecks).toBe(before);
});

it("checks only the changed slide on each step of a drag of a chart, or of a shape beside it", () => {
  // A chart is a custom element. Its references are checked against the whole document, but the rest of the document
  // does not need to be validated again.
  let wholeChecks = 0;
  const counted = {
    ...validation,
    checks: {
      ...validation.checks,
      deck: (value: unknown) => {
        wholeChecks++;
        return validation.checks.deck!(value);
      },
    },
  };
  const incremental = createSlideSdk({
    ...officeExtension,
    drawing: { ...officeExtension.drawing, diagnosticReuse: { ...reuse, model: counted } },
  });
  const deck = view();
  deck.slides[0]!.elements.push(
    createChart("chart", createFrame(0, 1200000, 2000000, 1500000), {
      kind: "bar",
      title: "",
      categories: ["a", "b"],
      series: [{ name: "s", values: [1, 2], color: { kind: "theme", value: "accent1" } }],
    }),
  );
  const document = incremental.storeDocument(deck);
  const a = incremental.createEditor(document);
  const b = createSlideSdk(wholeDocument).createEditor(document);
  const before = wholeChecks;
  const move = (elementId: string, x: number): Operation[] => [
    { type: "setElementProps", elementId, props: { frame: createFrame(x, 1200000, 2000000, 1500000) } },
  ];
  for (const [id, x] of [
    ["chart", 100000],
    ["chart", 200000],
    ["a-1", 300000],
  ] as const)
    expect(a.propose({ baseVersion: a.version, operations: move(id, x) })).toEqual(
      b.propose({ baseVersion: b.version, operations: move(id, x) }),
    );
  expect(a.transact({ operations: move("chart", 400000) })).toEqual(b.transact({ operations: move("chart", 400000) }));
  expect(a.drawingDeck()).toEqual(b.drawingDeck());
  expect(wholeChecks).toBe(before);
});
