import { expect, it } from "vitest";
import { smartArtCompositeFrames } from "./diagram.ts";
import type { SmartArtCompositeLayout } from "./diagram-schema.ts";
import { createFrame } from "./frame.ts";

// 公開POI資料smartart-simpleのvenn1の先頭項目を、上下対称の2項目にした制約。
// 図全体は横長でも、aspect=1の配置を中央に収めて正円を保つ。
const layout: SmartArtCompositeLayout = {
  maxChildren: 7,
  variants: [
    {
      count: 2,
      aspect: 1,
      slots: [
        { shape: "circ1", text: "circ1Tx" },
        { shape: "circ2", text: "circ2Tx" },
      ],
      constraints: [
        { target: "circ1", type: "ctrX", reference: "w", factor: 0.5 },
        { target: "circ1", type: "ctrY", reference: "w", factor: 0.27 },
        { target: "circ1", type: "w", reference: "w", factor: 0.52 },
        { target: "circ1", type: "h", reference: "h", factor: 0.52 },
        { target: "circ1Tx", type: "l", reference: "w", factor: 0.3 },
        { target: "circ1Tx", type: "t", reference: "h", factor: 0.08 },
        { target: "circ1Tx", type: "w", reference: "w", factor: 0.4 },
        { target: "circ1Tx", type: "h", reference: "h", factor: 0.165 },
        { target: "circ2", type: "ctrX", reference: "w", factor: 0.5 },
        { target: "circ2", type: "ctrY", reference: "h", factor: 0.73 },
        { target: "circ2", type: "w", reference: "w", factor: 0.52 },
        { target: "circ2", type: "h", reference: "h", factor: 0.52 },
      ],
    },
  ],
};

it("SmartArtの明示的な制約から、原本の円と本文の矩形を求める", () => {
  const frames = smartArtCompositeFrames(layout, 2, createFrame(0, 0, 1439862, 939800));
  expect(frames.get("circ1")).toMatchObject({ x: 475583, y: 9398, cx: 488696, cy: 488696 });
  expect(frames.get("circ1Tx")).toMatchObject({ x: 531971, y: 75184, cx: 375920, cy: 155067 });
  const shifted = smartArtCompositeFrames(layout, 2, createFrame(1000, -2000, 1439862, 939800));
  expect(shifted.get("circ1")!.x).toBe(frames.get("circ1")!.x + 1000);
  expect(shifted.get("circ1")!.y).toBe(frames.get("circ1")!.y - 2000);
});

it("縦長の親では高さ方向を中央に収め、右端・下端の制約は長さを引いて置く", () => {
  const copy = structuredClone(layout);
  const constraints = copy.variants[0]!.constraints.filter((c) => c.target === "circ1Tx");
  constraints[0]!.type = "r";
  constraints[0]!.factor = 0.95;
  constraints[1]!.type = "b";
  constraints[1]!.factor = 0.92;
  copy.variants[0]!.constraints = constraints;
  expect(smartArtCompositeFrames(copy, 2, createFrame(0, 0, 1000, 2000)).get("circ1Tx")).toMatchObject({
    x: 550,
    y: 1255,
    cx: 400,
    cy: 165,
  });
});

it("未対応の項目数と解けない制約を推測で補わない", () => {
  expect(() => smartArtCompositeFrames(layout, 8, createFrame(0, 0, 1000, 1000))).toThrow(/layout definition/);
  const copy = structuredClone(layout);
  copy.variants[0]!.constraints = copy.variants[0]!.constraints.filter((c) => c.type !== "w");
  expect(() => smartArtCompositeFrames(copy, 2, createFrame(0, 0, 1000, 1000))).toThrow(/width and height/);
});
