import { expect, it } from "vitest";
import { createEmptyDeck, createFrame, createShape, createSlide, type Deck, type EqualGap, snapMove, snapPoint } from "./index.ts";

/** A slide of rectangles by id: left, top, width and height. */
function deckOf(boxes: Record<string, [number, number, number, number]>): Deck {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide(
      "s",
      Object.entries(boxes).map(([id, at]) => createShape(id, "rect", createFrame(...at))),
    ),
  );
  return deck;
}
const distances = (gaps: readonly EqualGap[]) => gaps.map(({ axis, from, to, at }) => [axis, from, to, at]);

it("places an element in the middle between two neighbors", () => {
  const deck = deckOf({ a: [1000, 5000, 1000, 1000], b: [8000, 5100, 1000, 1000], moved: [3000, 5050, 1700, 1000] });
  const snap = snapMove(deck, ["moved"], 1130, 0, 50);
  expect(snap.dx).toBe(1150);
  expect(snap.guides.filter((guide) => guide.axis === "x")).toEqual([]);
  // The distances are drawn in the middle of what the two elements have in common.
  expect(distances(snap.gaps)).toEqual([
    ["x", 2000, 4150, 5500],
    ["x", 5850, 8000, 5550],
  ]);
  // Farther than the tolerance, nothing moves and nothing shows.
  expect(snapMove(deck, ["moved"], 1000, 0, 50)).toMatchObject({ dx: 1000, gaps: [] });
});

it("continues the distance of a row and of a column on either side", () => {
  const row = deckOf({ a: [1000, 5000, 1000, 1000], b: [2700, 5000, 1000, 1000], moved: [9000, 5000, 1300, 1000] });
  expect(snapMove(row, ["moved"], -4590, 0, 50).dx).toBe(-4600);
  expect(distances(snapMove(row, ["moved"], -4590, 0, 50).gaps)).toEqual([
    ["x", 2000, 2700, 5500],
    ["x", 3700, 4400, 5500],
  ]);
  const column = deckOf({ moved: [5000, 9000, 1000, 1300], a: [5000, 4000, 1000, 1000], b: [5000, 5700, 1000, 1000] });
  const above = snapMove(column, ["moved"], 0, -7020, 50);
  expect(above.dy).toBe(-7000);
  expect(distances(above.gaps)).toEqual([
    ["y", 3300, 4000, 5500],
    ["y", 5000, 5700, 5500],
  ]);
});

it("takes only neighbors that share some of the other axis, and passes over what is behind the element", () => {
  const boxes = { a: [1000, 5000, 1000, 1000], b: [8000, 5000, 1000, 1000], moved: [3000, 5000, 1700, 1000] } as const;
  const away = deckOf({ ...boxes, b: [8000, 7000, 1000, 1000], moved: [3000, 5000, 1700, 1000], a: [1000, 5000, 1000, 1000] });
  expect(snapMove(away, ["moved"], 1130, 0, 50).gaps).toEqual([]);
  const background = deckOf({ back: [500, 4500, 8900, 2000], a: [...boxes.a], b: [...boxes.b], moved: [...boxes.moved] });
  expect(snapMove(background, ["moved"], 1130, 0, 50).dx).toBe(1150);
});

it("prefers the nearer of an edge and a distance, and shows both when both hold", () => {
  // The middle between a and b is 4150. An edge of c lies at 4120.
  const deck = deckOf({
    a: [1000, 5000, 1000, 1000],
    b: [8000, 5000, 1000, 1000],
    c: [4120, 100, 90, 90],
    moved: [3000, 5000, 1700, 1000],
  });
  expect(snapMove(deck, ["moved"], 1115, 0, 50)).toMatchObject({ dx: 1120, gaps: [] });
  expect(snapMove(deck, ["moved"], 1145, 0, 50).dx).toBe(1150);
  const both = deckOf({
    a: [1000, 5000, 1000, 1000],
    b: [8000, 5000, 1000, 1000],
    c: [4150, 100, 90, 90],
    moved: [3000, 5000, 1700, 1000],
  });
  const snap = snapMove(both, ["moved"], 1140, 0, 50);
  expect([snap.dx, snap.guides.some((guide) => guide.axis === "x" && guide.position === 4150), snap.gaps.length]).toEqual([1150, true, 2]);
});

it("lets copies meet the elements that they were made from", () => {
  const deck = deckOf({ a: [1000, 5000, 1000, 1000], b: [2700, 5000, 1000, 1000] });
  // A copy of b continues the row of a and b.
  expect(snapMove(deck, ["b"], 1690, 0, 50, true).dx).toBe(1700);
  expect(snapMove(deck, ["b"], 1690, 0, 50).dx).toBe(1690);
});

it("moves the corner of a new frame to the edges and the centers that are near", () => {
  const deck = deckOf({ a: [1000, 5000, 1000, 600] });
  expect(snapPoint(deck, deck.slides[0]!.id, { x: 2030, y: 5320 }, 50)).toEqual({
    x: 2000,
    y: 5300,
    guides: [
      { axis: "x", position: 2000 },
      { axis: "y", position: 5300 },
    ],
  });
  // One axis can meet something without the other, and the middle of the slide counts too.
  const { cx } = deck.slideSize;
  expect(snapPoint(deck, deck.slides[0]!.id, { x: cx / 2 + 20, y: 9000 }, 50)).toEqual({
    x: cx / 2,
    y: 9000,
    guides: [{ axis: "x", position: cx / 2 }],
  });
  expect(snapPoint(deck, deck.slides[0]!.id, { x: 2060, y: 9000 }, 50)).toEqual({ x: 2060, y: 9000, guides: [] });
});
