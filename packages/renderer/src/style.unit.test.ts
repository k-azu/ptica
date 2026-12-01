import { expect, it } from "vitest";
import { cssFontFamily } from "./style.ts";

it("CSSは指定されたフォントを優先してOS間の別名へフォールバックする", () => {
  expect(cssFontFamily("YuGothic")).toBe('"YuGothic", "游ゴシック", "Yu Gothic", "游ゴシック体", "Calibri", sans-serif');
  expect(cssFontFamily("Yu Gothic UI")).toBe('"Yu Gothic UI", "Calibri", sans-serif');
  expect(cssFontFamily('a"b\\c')).toBe('"a\\"b\\\\c", "Calibri", sans-serif');
});
