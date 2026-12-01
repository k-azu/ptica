import { expect, it } from "vitest";
import { canonicalFontFamily, fontFamilyNames } from "./font-names.ts";

it("游書体のOS間の別名をまとめ、代替候補は元の指定名を優先する", () => {
  expect(canonicalFontFamily("YuGothic")).toBe("游ゴシック");
  expect(canonicalFontFamily("Yu Gothic")).toBe("游ゴシック");
  expect(canonicalFontFamily("游明朝体")).toBe("游明朝");
  expect(fontFamilyNames("YuMincho")).toEqual(["YuMincho", "游明朝", "Yu Mincho", "游明朝体"]);
  expect(fontFamilyNames("Yu Gothic UI")).toEqual(["Yu Gothic UI"]);
  expect(fontFamilyNames("Custom Font")).toEqual(["Custom Font"]);
});
