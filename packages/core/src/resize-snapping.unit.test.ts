import {
  applyOperation,
  createEmptyDeck,
  createFrame,
  createGroup,
  createImage,
  createShape,
  createSlide,
  type ResizeDirection,
  resizeHandlePoint,
  resizeImage,
  resizeShape,
  snapResize,
} from "@ptica/core/engine";
import { expect, it } from "vitest";

function fixture() {
  const deck = createEmptyDeck();
  deck.slideSize = { cx: 10000, cy: 8000 };
  deck.slides = [
    createSlide("s", [
      createShape("a", "rect", createFrame(1000, 1000, 2000, 1000)),
      createShape("b", "rect", createFrame(4000, 3000, 2000, 1000)),
    ]),
  ];
  return deck;
}

it("角を他要素の辺・中央に吸着させ、対角と元の文書を保つ", () => {
  const deck = fixture();
  const result = snapResize(deck, ["a"], "se", 995, 1496, 6);
  expect(result).toEqual({
    dx: 1000,
    dy: 1500,
    guides: [
      { axis: "x", position: 4000 },
      { axis: "y", position: 3500 },
    ],
  });
  const after = applyOperation(deck, resizeShape(deck.slides[0]!.elements[0]!, "se", result.dx, result.dy)[0]!).deck;
  expect(after.slides[0]!.elements[0]!.frame).toMatchObject({ x: 1000, y: 1000, cx: 3000, cy: 2500 });
  expect(deck.slides[0]!.elements[0]!.frame.cx).toBe(2000);
  expect(snapResize(deck, ["a"], "se", 993, 1493, 6)).toEqual({ dx: 993, dy: 1493, guides: [] });
});

it("辺は動く軸だけを吸着し、スライド中央・端と完全一致も扱う", () => {
  const deck = fixture();
  expect(snapResize(deck, ["a"], "e", 1994, 500, 6)).toEqual({ dx: 2000, dy: 0, guides: [{ axis: "x", position: 5000 }] });
  expect(snapResize(deck, ["a"], "w", -996, 0, 6)).toEqual({ dx: -1000, dy: 0, guides: [{ axis: "x", position: 0 }] });
  expect(snapResize(deck, ["a"], "s", 200, 2000, 0)).toEqual({ dx: 0, dy: 2000, guides: [{ axis: "y", position: 4000 }] });
  // 選択自身の辺と別スライドの要素には吸着しない。
  deck.slides.push(createSlide("other", [createShape("c", "rect", createFrame(3300, 2500, 100, 100))]));
  expect(snapResize(deck, ["a"], "e", 4, 0, 6).guides).toEqual([]);
  expect(snapResize(deck, ["a"], "e", 296, 0, 6).guides).toEqual([]);
});

it("回転・反転した全方向のリサイズでも対向点を保ち、ガイドの座標に届く", () => {
  const opposites: Record<ResizeDirection, ResizeDirection> = { nw: "se", n: "s", ne: "sw", e: "w", se: "nw", s: "n", sw: "ne", w: "e" };
  for (const rot of [0, 5400000, 2700000, 1230000])
    for (const flipH of [false, true])
      for (const flipV of [false, true])
        for (const direction of Object.keys(opposites) as ResizeDirection[]) {
          const deck = fixture(),
            el = deck.slides[0]!.elements[0]!;
          el.frame = { ...createFrame(10000, 10000, 2000, 1000), rot, flipH, flipV };
          const desired = applyOperation(deck, resizeShape(el, direction, 200, 100)[0]!).deck.slides[0]!.elements[0]!.frame;
          const point = resizeHandlePoint(desired, direction);
          deck.slides[0]!.elements[1]!.frame = createFrame(Math.round(point.x), Math.round(point.y), 300, 300);
          const result = snapResize(deck, ["a"], direction, 197, 98, 6);
          // The target sits on the handle, so a corner handle snaps on both axes and an edge handle on one.
          expect(result.guides, `${rot}/${flipH}/${flipV}/${direction}`).toHaveLength(direction.length);
          const actual = applyOperation(deck, resizeShape(el, direction, result.dx, result.dy)[0]!).deck.slides[0]!.elements[0]!.frame;
          const anchor = resizeHandlePoint(actual, direction),
            fixed = resizeHandlePoint(actual, opposites[direction]);
          const before = resizeHandlePoint(el.frame, opposites[direction]);
          expect(Math.abs(fixed.x - before.x)).toBeLessThanOrEqual(1);
          expect(Math.abs(fixed.y - before.y)).toBeLessThanOrEqual(1);
          for (const guide of result.guides) expect(Math.abs(anchor[guide.axis] - guide.position)).toBeLessThanOrEqual(1);
        }
});

it("画像・グループは縦横比を保ち、両軸で競合するガイドのうち近い方へ吸着する", () => {
  for (const kind of ["image", "group"] as const) {
    const deck = fixture();
    const f = createFrame(1000, 1000, 2000, 1000);
    const el = kind === "image" ? createImage("a", "asset", f) : createGroup("a", [createShape("child", "rect", f)]);
    deck.slides[0]!.elements[0] = el;
    // x=4000 と y=2501 を同時に満たすことはできない。近い x=4000 を優先する。
    deck.slides[0]!.elements[1]!.frame = createFrame(4000, 2501, 1000, 1000);
    const result = snapResize(deck, ["a"], "se", 996, 498, 6);
    expect(result.guides).toEqual([{ axis: "x", position: 4000 }]);
    const op = resizeImage(el, "se", result.dx, result.dy)[0]!;
    expect(op).toMatchObject({ props: { frame: { x: 1000, y: 1000, cx: 3000, cy: 1500 } } });
  }
});

it("回転した辺の動かない座標には吸着せず、ガイドまで遠回りする候補も除く", () => {
  const deck = fixture();
  deck.slides[0]!.elements[0]!.frame.rot = 5400000;
  const snapped = snapResize(deck, ["a"], "e", 496, 0, 6);
  expect(snapped.guides).toEqual([{ axis: "y", position: 3000 }]);
  deck.slides[0]!.elements[0]!.frame.rot = 60;
  const p = resizeHandlePoint(deck.slides[0]!.elements[0]!.frame, "e");
  deck.slides[0]!.elements[1]!.frame = createFrame(6000, Math.round(p.y + 4), 1000, 1000);
  expect(snapResize(deck, ["a"], "e", 200, 0, 6).guides).toEqual([]);
});

it("最小寸法を越える吸着は行わず、不正な対象・値を拒否する", () => {
  const deck = fixture();
  deck.slides[0]!.elements[1]!.frame.x = 999;
  expect(snapResize(deck, ["a"], "e", -1998, 0, 6).guides).toEqual([]);
  expect(() => snapResize(deck, ["missing"], "e", 0, 0, 6)).toThrow(expect.objectContaining({ code: "invalid-target" }));
  expect(() => snapResize(deck, ["a"], "e", NaN, 0, 6)).toThrow(expect.objectContaining({ code: "invalid-snap" }));
  expect(() => snapResize(deck, ["a"], "e", 0, 0, -1)).toThrow(expect.objectContaining({ code: "invalid-snap" }));
  deck.slides[0]!.elements.push(createGroup("g", [createShape("child", "rect", createFrame(0, 0, 100, 100))]));
  expect(() => snapResize(deck, ["child"], "e", 0, 0, 6)).toThrow(expect.objectContaining({ code: "invalid-target" }));
  expect(() => snapResize(deck, ["g"], "e", 0, 0, 6)).toThrow(expect.objectContaining({ code: "invalid-target" }));
});
