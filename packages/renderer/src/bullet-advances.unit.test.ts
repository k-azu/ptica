import { readFileSync } from "node:fs";
import { expect, it } from "vitest";
import { quantizedTextAdvance } from "./bullet-advances.ts";

// 入力の字幅とPowerPointのPNGで測った字送り。フォント本体や個人環境は試験へ持ち込まない。
const reference = JSON.parse(readFileSync(new URL("../../../tools/visual/fixtures/bullet-advances.json", import.meta.url), "utf8")) as {
  pointPixels: number;
  cases: { text: string; fontSize: number; glyphAdvances: number[]; shapedAdvance: number; expectedAdvance: number }[];
};
it.each(reference.cases)("PowerPointのPNGで測った$text・$fontSize ptの字送りに一致する", (c) => {
  expect(quantizedTextAdvance(c.glyphAdvances, c.shapedAdvance, reference.pointPixels / 8)).toBeCloseTo(c.expectedAdvance, 3);
});
