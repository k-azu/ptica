import {
  type Connection,
  connectionPoint,
  createEmptyDeck,
  createFrame,
  createShape,
  createSlide,
  type Deck,
  Editor,
  type Frame,
  framePointToParent,
  lineEndpoints,
  moveLineEnd,
  type PresetGeometry,
  type ShapeElement,
  shapeOutline,
  validateDeck,
} from "@ptica/core/engine";
import { describe, expect, it } from "vitest";

type Side = Connection["side"];
const OUTWARD = { top: [0, -1], bottom: [0, 1], left: [-1, 0], right: [1, 0] } as const;

const line = (deck: Deck): ShapeElement => deck.slides[0]!.elements.at(-1) as ShapeElement;
const sign = (value: number) => (Math.abs(value) < 1 ? 0 : Math.sign(value));

/** The directions in which the drawn line leaves its start and arrives at its end, on the slide. */
function directions(shape: ShapeElement): { leaves: number[]; arrives: number[] } {
  const numbers = shapeOutline(shape)
    .paths[0]!.d.match(/-?[\d.]+/g)!
    .map(Number);
  const points = Array.from({ length: numbers.length / 2 }, (_, i) =>
    framePointToParent(shape.frame, { x: numbers[2 * i]!, y: numbers[2 * i + 1]! }),
  );
  const between = (a: number, b: number) => [sign(points.at(b)!.x - points.at(a)!.x), sign(points.at(b)!.y - points.at(a)!.y)];
  return { leaves: between(0, 1), arrives: between(-2, -1) };
}

describe("a connected curve while its shapes move", () => {
  // DrawingML draws a connector so that it leaves along the x axis of its frame. A quarter turn of the frame stands for
  // one that leaves up or down, and flips and a half turn for the other quadrants. to is where the end is from the start.
  const placed = [
    { rot: 0, flipH: false, flipV: false, to: [1, 1] },
    { rot: 0, flipH: false, flipV: true, to: [1, -1] },
    { rot: 10800000, flipH: false, flipV: false, to: [-1, -1] },
    { rot: 10800000, flipH: false, flipV: true, to: [-1, 1] },
    { rot: 16200000, flipH: true, flipV: false, to: [1, 1] },
    { rot: 5400000, flipH: false, flipV: false, to: [-1, 1] },
    { rot: 5400000, flipH: true, flipV: true, to: [1, -1] },
    { rot: 16200000, flipH: false, flipV: true, to: [-1, -1] },
  ] as const;
  const curves = ["curvedConnector2", "curvedConnector3", "curvedConnector4", "curvedConnector5"] as const;

  const [width, height] = [1500001, 900003];
  function connected(geometry: PresetGeometry, { rot, flipH, flipV, to }: (typeof placed)[number]) {
    const vertical = rot % 10800000 !== 0;
    const size = vertical ? { cx: height, cy: width } : { cx: width, cy: height };
    const center = { x: 6000000, y: 4000000 };
    const frame: Frame = {
      x: Math.round(center.x - size.cx / 2),
      y: Math.round(center.y - size.cy / 2),
      ...size,
      rot,
      flipH,
      flipV,
    };
    const curve = createShape("curve", geometry, frame, { fill: { kind: "none" } });
    const ends = lineEndpoints(curve);
    // The even curves turn once more, so they arrive across the direction in which they leave.
    const [dx, dy] = to;
    const along = (axis: boolean, direction: number): Side =>
      axis ? (direction > 0 ? "right" : "left") : direction > 0 ? "bottom" : "top";
    const startSide = along(!vertical, vertical ? dy : dx);
    const across = Number(geometry.at(-1)) % 2 === 0;
    const endSide = along(vertical === across, -(vertical === across ? dx : dy));
    const beside = (point: { x: number; y: number }, side: Side) => {
      const [x, y] = OUTWARD[side];
      return createFrame(point.x - 500000 - x * 500000, point.y - 500000 - y * 500000, 1000000, 1000000);
    };
    const deck = createEmptyDeck();
    deck.slides.push(
      createSlide("s", [
        createShape("from", "rect", beside(ends.start, startSide)),
        createShape("to", "rect", beside(ends.end, endSide)),
        {
          ...curve,
          connections: { start: { elementId: "from", side: startSide }, end: { elementId: "to", side: endSide } },
        },
      ]),
    );
    expect(validateDeck(deck)).toEqual([]);
    return deck;
  }

  it.each(curves.flatMap((geometry) => placed.map((from) => [geometry, `${from.rot / 60000}° ${from.to}`, from] as const)))(
    "keeps the directions of its ends: %s at %s",
    (geometry, _, from) => {
      const deck = connected(geometry, from);
      const editor = new Editor(deck);
      const before = directions(line(editor.deck));
      expect(before.leaves).toEqual([...OUTWARD[line(deck).connections!.start!.side]]);
      const frameOf = (id: string) => editor.deck.slides[0]!.elements.find((el) => el.id === id)!.frame;
      for (const [id, dx, dy] of [
        ["to", 300001 * from.to[0], 200003 * from.to[1]],
        ["from", -100001 * from.to[0], -400003 * from.to[1]],
      ] as const) {
        const frame = frameOf(id);
        expect(
          editor.transact({
            operations: [{ type: "setElementProps", elementId: id, props: { frame: { ...frame, x: frame.x + dx, y: frame.y + dy } } }],
          }).ok,
        ).toBe(true);
        expect(directions(line(editor.deck))).toEqual(before);
        const ends = lineEndpoints(line(editor.deck));
        for (const [end, other] of [
          ["start", "from"],
          ["end", "to"],
        ] as const) {
          const target = editor.deck.slides[0]!.elements.find((el) => el.id === other)!;
          const at = connectionPoint(target, line(editor.deck).connections![end]!.side);
          expect(Math.hypot(ends[end].x - at.x, ends[end].y - at.y)).toBeLessThanOrEqual(1.5);
        }
      }
      expect(validateDeck(editor.deck)).toEqual([]);
      while (editor.canUndo) editor.undo();
      expect(editor.deck).toEqual(deck);
    },
  );

  it.each(curves)("keeps the directions of its ends while a free end moves: %s", (geometry) => {
    for (const from of placed) {
      const deck = createEmptyDeck();
      deck.slides.push(createSlide("s", [{ ...line(connected(geometry, from)), connections: undefined }].map(withoutConnections)));
      const editor = new Editor(deck);
      const before = directions(line(editor.deck));
      const { end } = lineEndpoints(line(editor.deck));
      const point = { x: end.x + 200001 * from.to[0], y: end.y + 100003 * from.to[1] };
      expect(editor.transact({ operations: moveLineEnd(editor.deck, "curve", "end", point, null) }).ok).toBe(true);
      expect(directions(line(editor.deck))).toEqual(before);
      expect(lineEndpoints(line(editor.deck)).end).toEqual(point);
    }
  });
});

function withoutConnections({ connections: _, ...shape }: Omit<ShapeElement, "connections"> & { connections?: undefined }): ShapeElement {
  return shape;
}
