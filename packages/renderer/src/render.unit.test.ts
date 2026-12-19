import { splitByScript } from "@ptica/renderer/engine";
import { describe, expect, it } from "vitest";

describe("splitByScript", () => {
  it("補助漢字を東アジア用フォントに割り当て、絵文字とは区別する", () => {
    expect(splitByScript("𠮷野家𰀀😀A")).toEqual([
      { text: "𠮷野家𰀀", script: "eastAsian" },
      { text: "😀A", script: "latin" },
    ]);
  });
  it("splits kana, kanji and full-width punctuation from Latin text", () => {
    expect(splitByScript("PowerPointの互換性（v1）")).toEqual([
      { text: "PowerPoint", script: "latin" },
      { text: "の互換性（", script: "eastAsian" },
      { text: "v1", script: "latin" },
      { text: "）", script: "eastAsian" },
    ]);
  });
  it("「×」は和文の書体で描き、同じ種類の未確認の記号は欧文のまま", () => {
    expect(splitByScript("3in×2in÷")).toEqual([
      { text: "3in", script: "latin" },
      { text: "×", script: "eastAsian" },
      { text: "2in÷", script: "latin" },
    ]);
  });
});
