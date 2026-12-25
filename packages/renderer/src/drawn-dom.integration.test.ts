// @vitest-environment happy-dom
// The canvas and text editing find what the renderer drew only through these functions, so they must keep finding
// the same nodes when the drawn DOM changes.
import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createParagraph,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
} from "@ptica/extension-office/model";
import { renderSlide } from "@ptica/renderer";
import {
  domFromTextPosition,
  drawnCellAt,
  drawnElement,
  drawnElementId,
  drawnElementPath,
  drawnText,
  textPositionFromDom,
} from "@ptica/renderer/engine";
import { expect, it } from "vitest";

function drawn() {
  const deck = createEmptyDeck();
  const box = createTextBox("box", createFrame(0, 0, 3000000, 1000000), createTextBody([createParagraph([createTextRun("Hello")])]));
  const table = createTable("table", createFrame(0, 2000000, 3000000, 1000000), 1, 2);
  table.cells[1]!.text = createTextBody([createParagraph([createTextRun("Cell")])]);
  deck.slides.push(createSlide("s", [createGroup("group", [box]), table]));
  const slide = renderSlide(deck, deck.slides[0]!).element;
  document.body.append(slide);
  return { slide, table };
}

it("finds the text of an element and of a table cell, and maps its positions", () => {
  const { slide, table } = drawn();
  const element = drawnElement(slide, "box")!;
  expect(drawnElementId(element)).toBe("box");
  const text = drawnText(element)!;
  expect(text.textContent).toMatch(/^Hello/);
  const { node, offset } = domFromTextPosition(text, 3);
  expect(textPositionFromDom(text, node, offset)).toBe(3);
  const cellId = table.cells[1]!.id;
  const cellText = drawnText(drawnElement(slide, "table")!, { cellId })!;
  expect(cellText.textContent).toMatch(/^Cell/);
  expect(drawnCellAt(cellText.firstChild)).toEqual({ tableId: "table", cellId });
});

it("gives the elements that hold a point, from the one on the slide to the innermost child, and nothing outside an element", () => {
  const { slide } = drawn();
  const text = drawnText(drawnElement(slide, "box")!)!;
  expect(drawnElementPath(slide, text.firstChild)).toEqual(["group", "box"]);
  expect(drawnElementPath(slide, drawnElement(slide, "group"))).toEqual(["group"]);
  expect(drawnElementPath(slide, slide)).toEqual([]);
  expect(drawnCellAt(text)).toBeUndefined();
});
