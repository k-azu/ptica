import { bulletNumbers, createParagraph, createTextRun } from "@ptica/core/engine";
import { expect, it } from "vitest";

const para = (startAt = 3, level = 0, restart?: boolean) =>
  createParagraph([createTextRun("本文")], {
    level,
    bullet: { kind: "number", scheme: "arabicPeriod", startAt, ...(restart !== undefined ? { restart } : {}) },
  });

it("番号は階層・形式ごとに継続し、明示した段落だけで振り直す", () => {
  expect(bulletNumbers([para(), para(), para(1, 1), para(), para(8, 0, true), para(), createParagraph([]), para()])).toEqual([
    "3.",
    "4.",
    "1.",
    "5.",
    "8.",
    "9.",
    undefined,
    "3.",
  ]);
  expect(bulletNumbers([createParagraph([], { bullet: { kind: "number", scheme: "circleNumDbPlain", startAt: 21 } })])).toEqual(["㉑"]);
});
