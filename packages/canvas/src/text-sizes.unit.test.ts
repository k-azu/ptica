import { expect, it } from "vitest";
import { stepTextSize } from "./text-sizes.ts";

it("steps through the sizes that the lists offer, also from one between them, and goes on past their ends", () => {
  const steps = (size: number, by: 1 | -1, count: number) => {
    const sizes = [size];
    for (let i = 0; i < count; i++) sizes.push(stepTextSize(sizes.at(-1)!, by));
    return sizes.slice(1);
  };
  expect(steps(1000, 1, 3)).toEqual([1050, 1100, 1200]);
  expect(steps(1300, 1, 1)).toEqual([1400]);
  expect(steps(1300, -1, 1)).toEqual([1200]);
  expect(steps(7200, 1, 3)).toEqual([9600, 10000, 11000]);
  expect(steps(11500, -1, 3)).toEqual([11000, 10000, 9600]);
  expect(steps(900, -1, 3)).toEqual([800, 700, 600]);
  expect(steps(650, 1, 2)).toEqual([700, 800]);
  expect([stepTextSize(100, -1), stepTextSize(400000, 1)]).toEqual([100, 400000]);
});
