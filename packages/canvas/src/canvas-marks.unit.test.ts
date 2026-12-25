import { readFileSync } from "node:fs";
import { MARKS } from "@ptica/interaction";
import { expect, it } from "vitest";

it("draws the marks on a slide in the same colors from the style sheet and from the code, in every theme", () => {
  const css = readFileSync("packages/canvas/canvas.css", "utf8");
  const values = (token: string) => [...css.matchAll(new RegExp(`${token}: ([^;]+);`, "g"))].map(([, value]) => value);
  // One declaration each: no theme changes them.
  expect(values("--pg-accent")).toEqual([MARKS.accent]);
  expect(values("--pg-mark-halo")).toEqual([MARKS.halo]);
  expect(values("--pg-mark-band")).toHaveLength(1);
});
