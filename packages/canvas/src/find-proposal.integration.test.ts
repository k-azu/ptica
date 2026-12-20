// @vitest-environment happy-dom
// Find searches the document that the canvas shows. While a proposal is shown, a match selects in the proposal as it
// does in the document: a match inside a group selects the group.
import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  Editor,
  type Operation,
} from "@ptica/core/app-api";
import { afterEach, expect, it } from "vitest";
import { SlideCanvas } from "./index.ts";

const canvases: SlideCanvas[] = [];
afterEach(() => {
  for (const canvas of canvases.splice(0)) canvas.dispose();
  document.body.replaceChildren();
});

const grouped = (group: string, text: string, value: string) =>
  createGroup(group, [createTextBox(text, createFrame(0, 0, 3000000, 1000000), createTextBody([createParagraph([createTextRun(value)])]))]);

function find(value: string, operations: Operation[] = []) {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("A", [grouped("g", "t", "hello")]), createSlide("B"));
  const editor = new Editor(deck);
  const root = document.createElement("div");
  document.body.append(root);
  const canvas = new SlideCanvas(root, { editor });
  canvases.push(canvas);
  if (operations.length) {
    const proposal = editor.propose({ baseVersion: editor.version, operations });
    expect(canvas.showProposal({ id: "p", label: "P", proposal })).toBe(true);
  }
  canvas.find.search(value, {});
  return { slide: canvas.state.slideId, selection: [...canvas.state.selection] };
}

it("selects the group of a match while a proposal is shown", () => {
  expect(find("hello")).toEqual({ slide: "A", selection: ["g"] });
  expect(find("hello", [{ type: "insertSlide", index: 0, slide: createSlide("X") }])).toEqual({ slide: "A", selection: ["g"] });
  const added: Operation = { type: "insertElement", slideId: "B", parentId: null, index: 0, element: grouped("g2", "t2", "world") };
  expect(find("world", [added])).toEqual({ slide: "B", selection: ["g2"] });
});
