import { applyOperation, createEmptyDeck, createFrame, createShape, createSlide, setConnectorKind } from "@ptica/core/engine";
import { OPERATIONS } from "@ptica/core/operations";
import { expect, it } from "vitest";
import { drawingPropertyChecks, storeDrawingOperations } from "./drawing-operations.ts";

it("すべてのOperationを、描画属性を運ぶかどうかで分類している", () => {
  expect(Object.keys(drawingPropertyChecks).sort()).toEqual(Object.keys(OPERATIONS).sort());
});

it("枠だけの変更は描画属性として扱わず、枠以外を含む変更は扱う", () => {
  expect(
    drawingPropertyChecks.setElementProps({
      type: "setElementProps",
      elementId: "a",
      props: { frame: { x: 0, y: 0, cx: 1, cy: 1, rot: 0, flipH: false, flipV: false } },
    }),
  ).toBe(false);
  expect(drawingPropertyChecks.setElementProps({ type: "setElementProps", elementId: "a", props: { fill: { kind: "none" } } })).toBe(true);
  expect(drawingPropertyChecks.setSlideProps({ type: "setSlideProps", slideId: "s", props: { hidden: true } })).toBe(false);
  expect(drawingPropertyChecks.setDeckProps({ type: "setDeckProps", props: { masters: null } })).toBe(true);
});

it("keeps the path of a connector whose geometry changes and whose path stays", () => {
  const connectorPath = {
    width: 3000000,
    height: 2000000,
    axis: "x" as const,
    points: [
      { x: 0, y: 0 },
      { x: 700000, y: 0 },
      { x: 700000, y: 2000000 },
      { x: 3000000, y: 2000000 },
    ],
  };
  const curve = createShape("c", "curvedConnector3", createFrame(0, 0, 3000000, 2000000), { connectorPath });
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [curve]));
  const [operation] = storeDrawingOperations((view) => view, deck, deck, setConnectorKind(deck, curve, "elbow"));
  expect(applyOperation(deck, operation!).deck.slides[0]!.elements[0]).toMatchObject({ geometry: "line", routing: "elbow", connectorPath });
});
