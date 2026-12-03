import { expect, it } from "vitest";
import type { CustomElement } from "./drawing-view.ts";
import { createFrame, createSlide } from "./index.ts";
import { checkSlideSchema } from "./initialize.ts";
import { freezeSnapshot } from "./snapshot.ts";

const chart = (x: number, data: unknown): CustomElement => ({
  type: "custom",
  id: "chart",
  name: "chart",
  role: "none",
  description: "",
  frame: createFrame(x, 0, 1000, 1000),
  extension: "test:chart",
  dataVersion: 1,
  data: data as CustomElement["data"],
  references: { assets: {}, elements: {} },
});

/** Frozen data that counts how often its keys are read. */
function counted(value: object): { data: object; reads: () => number } {
  let reads = 0;
  const data = new Proxy(Object.freeze(value), {
    ownKeys(target) {
      reads++;
      return Reflect.ownKeys(target);
    },
  });
  return { data, reads: () => reads };
}

it("checks the frozen data of a moved custom element once", () => {
  // The data of a chart can be large. A drag moves the element on every step and keeps its data.
  const { data, reads } = counted({ values: Object.freeze([Object.freeze({ x: 1 })]) });
  // Count the reads of the check alone, since freezing a slide also asks whether the data is frozen.
  const check = (x: number) => {
    const slide = freezeSnapshot(createSlide("s", [chart(x, data)]));
    const before = reads();
    expect(checkSlideSchema(slide)).toBe(true);
    return reads() - before;
  };
  expect(check(0)).toBeGreaterThan(0);
  expect(check(100)).toBe(0);
  expect(check(200)).toBe(0);
});

it("still checks data that is not frozen, and the rest of a moved custom element", () => {
  const data = { values: [{ x: 1 }] };
  const slide = createSlide("s", [chart(0, data)]);
  expect(checkSlideSchema(slide)).toBe(true);
  data.values.push({ x: Number.NaN });
  expect(checkSlideSchema(slide)).toBe(false);
  expect(checkSlideSchema(freezeSnapshot(createSlide("s", [chart(0, { values: [Number.NaN] })])))).toBe(false);
  const frozen = freezeSnapshot(createSlide("s", [chart(0, { values: [1] })]));
  expect(checkSlideSchema(frozen)).toBe(true);
  const element = frozen.elements[0] as CustomElement;
  expect(checkSlideSchema(freezeSnapshot(createSlide("s", [{ ...element, dataVersion: -1 }])))).toBe(false);
  expect(checkSlideSchema(freezeSnapshot(createSlide("s", [{ ...element, frame: createFrame(Number.NaN, 0, 1, 1) }])))).toBe(false);
});
