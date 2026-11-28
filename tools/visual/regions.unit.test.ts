import { describe, expect, it } from "vitest";
import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createShape,
  createSlide,
  type SlideElement,
} from "../../packages/extension-office/src/model.ts";
import { slideRegions } from "./regions.ts";

// 既定のスライド幅 12192000 EMU を 1280px で描くと、9525 EMU が 1px になる。
const px = (v: number) => v * 9525;
const shape = (id: string, x: number, y: number, w: number, h: number, rot = 0) =>
  createShape(id, "rect", { ...createFrame(px(x), px(y), px(w), px(h)), rot }, { line: { kind: "none" } });
const regions = (...elements: SlideElement[]) => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", elements));
  return slideRegions(deck, 0, 1280);
};

// 画像の比較は、要素の位置を画面の画素の範囲へ写してから切り出す。写し方がずれると、
// 自分の画像と参照の画像の同じ間違った場所を比べるため、比較の試験では失敗として現れない。
describe("要素の領域を画面の画素へ写す", () => {
  it("表示幅に合わせて縮尺し、上下左右に2pxの余白を足す", () => {
    expect(regions(shape("rect", 100, 50, 200, 100))).toEqual([{ elementId: "rect", x: 98, y: 48, width: 204, height: 104 }]);
    const deck = createEmptyDeck();
    deck.slides.push(createSlide("s", [shape("rect", 100, 50, 200, 100)]));
    expect(slideRegions(deck, 0, 640)).toEqual([{ elementId: "rect", x: 48, y: 23, width: 104, height: 54 }]);
  });

  it("回転した要素は見た目の外接矩形を使う", () => {
    expect(regions(shape("rot", 100, 50, 200, 100, 90 * 60000))).toEqual([{ elementId: "rot", x: 148, y: -2, width: 104, height: 204 }]);
  });

  it("グループの子は、グループの回転を掛けた位置で子ごとに返す", () => {
    const group = createGroup("g", [shape("left", 0, 0, 100, 100), shape("right", 100, 0, 100, 100)]);
    group.frame = { ...group.frame, rot: 90 * 60000 };
    expect(regions(group)).toEqual([
      { elementId: "left", x: 48, y: -52, width: 104, height: 104 },
      { elementId: "right", x: 48, y: 48, width: 104, height: 104 },
    ]);
  });
});
