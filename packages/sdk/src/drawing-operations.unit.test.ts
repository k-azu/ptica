import { OPERATIONS } from "@ptica/core/operations";
import { expect, it } from "vitest";
import { drawingPropertyChecks } from "./drawing-operations.ts";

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
