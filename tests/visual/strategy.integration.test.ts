import { createEmptyDeck, createFrame, createGroup, createShape, createSlide } from "@ptica/extension-office/model";
import { PNG } from "pngjs";
import { describe, expect, it } from "vitest";
import { compareAnchor } from "./anchors.ts";
import { assessSlide, compareLines, comparePixels, DEFAULT_LIMITS, type PdfTextItem } from "./compare.ts";
import { compareRegions, slideRegions } from "./regions.ts";

const fragment = (text: string, x: number, width: number): PdfTextItem => ({ text, x, y: 30, width, height: 20 });

describe("句読点の位置を直接検証する", () => {
  const reference = [fragment("前", 10, 20), fragment("。", 30, 20), fragment("後", 50, 20)];
  const anchor = { slideId: "s", elementId: "text", text: "。", edge: "end" as const };
  it("行全体の位置・幅が同じでも、内部の句読点の2px移動を検出する", () => {
    const shifted = reference.map((r, i) => ({ ...r, x: r.x + (i === 1 ? 2 : 0) }));
    const line = [fragment("前。後", 10, 60)];
    expect(compareLines(line, line, DEFAULT_LIMITS).issues).toEqual([]);
    expect(compareAnchor(reference, reference, anchor, 1).passed).toBe(true);
    expect(compareAnchor(shifted, reference, anchor, 1)).toMatchObject({ measured: true, passed: false, dx: 2 });
  });
  it("分割の違うPDFでも実在する文字境界は比較し、文字幅の等分はしない", () => {
    expect(compareAnchor([fragment("前。", 10, 40), reference[2]!], reference, anchor, 1).passed).toBe(true);
    expect(compareAnchor([fragment("前。後", 10, 60)], reference, anchor, 1)).toMatchObject({ measured: false, passed: false });
    expect(compareAnchor([], reference, anchor, 1).passed).toBe(false);
  });
  it("複数の句読点を出現順に指定できる", () => {
    const items = [...reference, fragment("。", 70, 20)];
    expect(compareAnchor(items, items, { ...anchor, occurrence: 1 }, 1).ours?.x).toBe(90);
    expect(compareAnchor(items, items, { ...anchor, occurrence: 2 }, 1).measured).toBe(false);
  });
});

const matching = { boxes: [], issues: [], diffRatio: 0, regions: [], missingContent: [], chartTexts: [] };
const blank = () => {
  const p = new PNG({ width: 1000, height: 600 });
  p.data.fill(255);
  return p;
};
function rect(png: PNG, x: number, y: number, width: number, height: number, color = [0, 0, 0, 255]) {
  for (let row = y; row < y + height; row++) for (let col = x; col < x + width; col++) png.data.set(color, (row * png.width + col) * 4);
  return png;
}

describe("局所的な見た目の劣化を検出する", () => {
  const reference = rect(blank(), 100, 100, 20, 20);
  const regions = [{ elementId: "small", x: 98, y: 98, width: 24, height: 24 }];
  it.each([
    ["小さな要素の欠落", () => blank()],
    ["2pxの移動", () => rect(blank(), 102, 100, 20, 20)],
    ["塗りの色の変更", () => rect(blank(), 100, 100, 20, 20, [255, 0, 0, 255])],
  ])("%sを、白い余白の割合に埋もれさせない", (_label, mutate) => {
    const ours = mutate();
    const global = comparePixels(ours, reference, 1).ratio;
    expect(global).toBeLessThan(DEFAULT_LIMITS.pixelRatio);
    const local = compareRegions(ours, reference, regions, DEFAULT_LIMITS.regionPixelRatio, 1);
    expect(local[0]!.passed).toBe(false);
    expect(assessSlide({ ...matching, diffRatio: global, regions: local }, DEFAULT_LIMITS)).toEqual({
      content: true,
      layout: true,
      appearance: false,
      passed: false,
    });
  });
  it("同じ画像は通し、未計測領域は合格にしない", () => {
    expect(compareRegions(reference, reference, regions, 0)[0]!.passed).toBe(true);
    expect(compareRegions(reference, reference, [{ ...regions[0]!, x: 2000 }], 0)[0]!.passed).toBe(false);
  });
  it("1pxの輪郭差は分離し、生の差を残す。細い線の欠落は消さない", () => {
    const shifted = rect(blank(), 101, 100, 20, 20);
    const result = comparePixels(shifted, reference, 1);
    expect(result.ratio).toBe(0);
    expect(result.rawRatio).toBeGreaterThan(0);
    expect(comparePixels(shifted, reference).ratio).toBeGreaterThan(0);
    const line = rect(blank(), 100, 100, 1, 20);
    expect(comparePixels(line, blank(), 1).ratio).toBeGreaterThan(0);
    expect(comparePixels(blank(), line, 1).ratio).toBeGreaterThan(0);
    const movedLine = rect(blank(), 102, 100, 1, 20);
    expect(compareRegions(movedLine, line, regions, DEFAULT_LIMITS.regionPixelRatio, 1)[0]!.passed).toBe(false);
  });
  it("細い線の濃淡の分散は同じインク量として扱い、生の差は残す", () => {
    const sharp = rect(blank(), 100, 100, 20, 1, [113, 113, 113, 255]);
    const distributed = rect(blank(), 100, 99, 20, 2, [191, 191, 191, 255]);
    const result = comparePixels(sharp, distributed, 1);
    expect(result.rawRatio).toBeGreaterThan(0);
    expect(result.ratio).toBeLessThan(result.rawRatio);
    expect(compareRegions(sharp, distributed, regions, DEFAULT_LIMITS.regionPixelRatio, 1)[0]!.passed).toBe(true);
  });
  it("祖先グループの回転を含めて、子の領域を文書から求める", () => {
    const deck = createEmptyDeck();
    const shape = createShape("child", "rect", createFrame(1000000, 1000000, 2000000, 1000000));
    deck.slides.push(createSlide("s", [createGroup("outer", [createGroup("inner", [shape])], { rot: 5400000 })]));
    const [r] = slideRegions(deck, 0, 1280);
    expect(r!.elementId).toBe("child");
    expect(r!.height).toBeGreaterThan(r!.width);
  });
  it("fails the layout when text or line breaks differ, even if the pictures match", () => {
    expect(assessSlide({ ...matching, boxes: [{ passed: false }] }, DEFAULT_LIMITS)).toEqual({
      content: true,
      layout: false,
      appearance: true,
      passed: false,
    });
    expect(compareLines([], [], DEFAULT_LIMITS).breaksMatch).toBe(false);
  });
});
