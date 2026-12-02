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
const wholeDocument = { ...officeExtension, drawing: { ...officeExtension.drawing, diagnosticReuse: { ...reuse, model: undefined } } };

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

it("checks only the changed slides of the drawing view and reports what validating the whole view reports", () => {
  // Count whole-document schema checks of the drawing view to see which edits validate the whole view.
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
  const whole = createSlideSdk(wholeDocument);
  const document = incremental.storeDocument(view());
  const a = incremental.createEditor(document);
  const b = whole.createEditor(document);
  const frame = (x: number) => createFrame(x, 100000, 1000000, 500000);
  const move = (elementId: string, x: number): Operation => ({ type: "setElementProps", elementId, props: { frame: frame(x) } });
  // Each step and whether it must validate the whole view: reordering, inserting and deleting reach beyond the slide.
  const steps: [Operation[], boolean][] = [
    [[move("a-1", 100000)], false],
    // The Office shape resolves to a new object on every resolve; an unchanged slide must still be reused.
    [[move("b-arrow", 300000)], false],
    // Two titles on the changed slide add a warning there, and the warnings of the other slides stay.
    [[{ type: "setElementProps", elementId: "a-1", props: { role: "title" } }], false],
    [[{ type: "setElementProps", elementId: "a-2", props: { role: "title" } }], false],
    [[{ type: "replaceText", elementId: "a-2", from: 0, to: 1, paragraphs: [createParagraph([createTextRun("x")])] }], false],
    [[{ type: "setElementProps", elementId: "a-2", props: { role: "body" } }], false],
    [[{ type: "moveSlide", slideId: "c", index: 0 }], true],
    [[move("b-arrow", 500000)], false],
    [[{ type: "insertSlide", index: 1, slide: createSlide("d") }], true],
    [[{ type: "deleteElement", elementId: "b-line" }], true],
    [[move("a-1", 700000)], false],
  ];
  for (const [operations, validatesWhole] of steps) {
    const before = wholeChecks;
    const proposal = (editor: typeof a) => editor.propose({ baseVersion: editor.version, operations });
    expect(proposal(a)).toEqual(proposal(b));
    const result = a.transact({ operations });
    expect(result).toEqual(b.transact({ operations }));
    expect(result.ok, JSON.stringify(result)).toBe(true);
    expect(a.deck).toEqual(b.deck);
    expect(wholeChecks > before, JSON.stringify(operations)).toBe(validatesWhole);
  }
  // The last version still reports the warning of the unchanged slide, as validating the whole view does.
  expect(a.transact({ operations: [move("a-2", 900000)] })).toMatchObject({
    ok: true,
    diagnostics: [{ severity: "warning", code: "multiple-titles", path: ["slides", 0] }],
  });
});
