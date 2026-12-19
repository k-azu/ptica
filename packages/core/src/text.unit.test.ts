import {
  createParagraph,
  createTextBody,
  createTextRun,
  extractText,
  formatText,
  mapTextPosition,
  replaceText,
  resolvePosition,
  styleAt,
  type TextBody,
  textLength,
} from "@ptica/core/engine";
import { describe, expect, it } from "vitest";

const plain = (body: TextBody) => body.paragraphs.map((p) => p.inlines.map((i) => (i.type === "text" ? i.text : "↵")).join("")).join("¶");

// "ab|cd" ¶ "efg"   （| は書式の境目）
function sample(): TextBody {
  return createTextBody([
    createParagraph([createTextRun("ab"), createTextRun("cd", { bold: true })], { align: "center" }),
    createParagraph([createTextRun("efg")], { align: "right" }),
  ]);
}

describe("positions", () => {
  it("counts paragraph separators as one", () => {
    const body = sample();
    expect(textLength(body)).toBe(8);
    expect(resolvePosition(body, 4)).toEqual({ index: 0, offset: 4 });
    expect(resolvePosition(body, 5)).toEqual({ index: 1, offset: 0 });
    expect(() => resolvePosition(body, 9)).toThrow(expect.objectContaining({ code: "invalid-range" }));
  });

  it("rejects positions inside a surrogate pair", () => {
    const body = createTextBody([createParagraph([createTextRun("a😀b")])]);
    expect(() => resolvePosition(body, 2)).toThrow(/surrogate/);
    expect(resolvePosition(body, 3)).toEqual({ index: 0, offset: 3 });
  });
});

describe("replaceText", () => {
  it("inserts within a paragraph and merges runs with the same style", () => {
    const body = sample();
    const out = replaceText(body, 1, 1, [createParagraph([createTextRun("X")])]);
    expect(plain(out)).toBe("aXbcd¶efg");
    expect(out.paragraphs[0]!.inlines).toHaveLength(2); // "aXb" と "cd"
  });

  it("splits a paragraph, keeping the original props on the first part", () => {
    const body = sample();
    const out = replaceText(body, 3, 3, [createParagraph([]), createParagraph([], { align: "left" })]);
    expect(plain(out)).toBe("abc¶d¶efg");
    expect(out.paragraphs.map((p) => p.align)).toEqual(["center", "left", "right"]);
  });

  it("merges paragraphs when deleting across a separator", () => {
    const out = replaceText(sample(), 3, 6, [createParagraph([])]);
    expect(plain(out)).toBe("abcfg");
    expect(out.paragraphs[0]!.align).toBe("center");
  });

  it("restores the original when replaced with the extracted content", () => {
    const body = sample();
    for (const [from, to] of [
      [0, 8],
      [1, 6],
      [4, 5],
      [5, 5],
      [2, 3],
    ] as const) {
      const removed = extractText(body, from, to);
      const fragment = [createParagraph([createTextRun("新しい")]), createParagraph([createTextRun("段落")], { level: 1 })];
      const changed = replaceText(body, from, to, fragment);
      const restored = replaceText(changed, from, from + 6, removed);
      expect(restored, `${from}-${to}`).toEqual(body);
    }
  });
});

describe("mapTextPosition", () => {
  const insert = { from: 3, to: 3, length: 2 };
  const replace = { from: 3, to: 6, length: 2 };
  it("keeps positions before the change and moves those after it by the change in length", () => {
    expect([2, 7].map((pos) => mapTextPosition(pos, insert))).toEqual([2, 9]);
    expect([2, 7].map((pos) => mapTextPosition(pos, replace))).toEqual([2, 6]);
  });
  it("keeps a position at an insertion before it, or after it with assoc 1", () => {
    expect(mapTextPosition(3, insert)).toBe(3);
    expect(mapTextPosition(3, insert, 1)).toBe(5);
  });
  it("keeps positions at the ends of a replaced range outside it", () => {
    for (const assoc of [-1, 1] as const) {
      expect(mapTextPosition(3, replace, assoc)).toBe(3);
      expect(mapTextPosition(6, replace, assoc)).toBe(5);
    }
  });
  it("keeps the offset of a position inside a replaced range, up to the length of the new text", () => {
    expect([4, 5].map((pos) => mapTextPosition(pos, replace))).toEqual([4, 5]);
    expect(mapTextPosition(4, { from: 3, to: 6, length: 0 })).toBe(3);
    expect(mapTextPosition(7, { from: 0, to: 10, length: 4 })).toBe(4);
  });
});

describe("formatText", () => {
  it("splits runs at the range boundaries", () => {
    const out = formatText(sample(), 1, 6, { italic: true });
    const runs = out.paragraphs.flatMap((p) => p.inlines.map((i) => [i.type === "text" ? i.text : "", i.style.italic]));
    expect(runs).toEqual([
      ["a", false],
      ["b", true],
      ["cd", true],
      ["e", true],
      ["fg", false],
    ]);
    expect(out.paragraphs.map((p) => p.align)).toEqual(["center", "right"]);
  });

  it("removes links with null", () => {
    const body = createTextBody([createParagraph([createTextRun("x", { link: { url: "https://example.com" } })])]);
    expect(formatText(body, 0, 1, { link: null }).paragraphs[0]!.inlines[0]!.style.link).toBeUndefined();
  });
});

describe("styleAt", () => {
  it("uses the character before the position, or after it at the start", () => {
    const body = sample();
    expect(styleAt(body, 2).bold).toBe(false);
    expect(styleAt(body, 3).bold).toBe(true);
    expect(styleAt(body, 0).bold).toBe(false);
  });
});
