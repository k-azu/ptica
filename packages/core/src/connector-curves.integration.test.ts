import {
  addConnector,
  type Connection,
  type ConnectorKind,
  connectionPoint,
  connectorKind,
  connectorPathPoints,
  createEmptyDeck,
  createFrame,
  createLine,
  createShape,
  createSlide,
  type Deck,
  Editor,
  type Frame,
  framePointToParent,
  insertConnectorSegmentDetour,
  lineEndpoints,
  moveBy,
  moveLineEnd,
  type Operation,
  type PresetGeometry,
  resetConnectorRoute,
  type ShapeElement,
  setConnectorKind,
  shapeOutline,
  validateDeck,
} from "@ptica/core/engine";
import { describe, expect, it } from "vitest";
import { moveShapeAdjustment, shapeAdjustmentHandles } from "./shape-adjustments.ts";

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

/** Two shapes and a line from the right side of one to the left side of the other. */
function joined(kind: ConnectorKind, at = { x: 3000000, y: 2000000 }) {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createShape("a", "rect", createFrame(0, 0, 1000000, 1000000)),
      createShape("b", "rect", createFrame(at.x, at.y, 1000000, 1000000)),
    ]),
  );
  const editor = new Editor(deck);
  const run = (operations: Operation[]) => {
    expect(editor.transact({ operations })).toMatchObject({ ok: true });
    expect(validateDeck(editor.deck)).toEqual([]);
  };
  run(addConnector(deck, "c", "a", "b"));
  const current = () => line(editor.deck);
  run(setConnectorKind(editor.deck, current(), kind));
  const corners = () => connectorPathPoints(current());
  return { editor, run, current, corners };
}

describe("choosing between straight, elbow and curve", () => {
  it.each(["elbow", "curved"] as const)("gives a connected line an automatic %s that follows its shapes", (kind) => {
    const { editor, run, current, corners } = joined(kind);
    expect(connectorKind(current())).toBe(kind);
    expect(current().routing).toBe("auto");
    expect(corners()).toEqual([
      { x: 1000000, y: 500000 },
      { x: 2000000, y: 500000 },
      { x: 2000000, y: 2500000 },
      { x: 3000000, y: 2500000 },
    ]);
    // Behind the other shape the line needs five segments to leave to the right and arrive from the left.
    run(moveBy(editor.deck, ["b"], -5000000, 0));
    expect(corners()).toHaveLength(6);
    expect(directions(current())).toEqual({ leaves: [1, 0], arrives: [1, 0] });
  });

  it("draws a curve through the middle of the segments of its route", () => {
    const { current } = joined("curved");
    expect(shapeOutline(current()).paths[0]!.d).toBe(
      "M 0 0 C 500000 0 1000000 500000 1000000 1000000 C 1000000 1500000 1500000 2000000 2000000 2000000",
    );
  });

  it("changes from one to the other and back without changing the ends", () => {
    const { run, editor, current } = joined("elbow");
    const elbow = current(),
      ends = lineEndpoints(elbow);
    for (const kind of ["curved", "straight", "curved", "elbow"] as const) {
      run(setConnectorKind(editor.deck, current(), kind));
      expect(connectorKind(current())).toBe(kind);
      expect(lineEndpoints(current())).toEqual(ends);
    }
    expect(current()).toEqual(elbow);
    expect(setConnectorKind(editor.deck, current(), "elbow")).toEqual([]);
  });

  it.each([["elbow", "curved"] as const, ["curved", "elbow"] as const])(
    "keeps the bend of a line that was %s and becomes %s",
    (from, to) => {
      const { editor, run, current, corners } = joined(from);
      const [handle] = shapeAdjustmentHandles(current());
      run(moveShapeAdjustment(current(), 0, { ...handle!, x: handle!.x + 400000 }));
      const bent = corners();
      expect(bent[1]!.x).toBe(2400000);
      expect(current().routing).not.toBe("auto");
      run(setConnectorKind(editor.deck, current(), to));
      expect(connectorKind(current())).toBe(to);
      expect(corners()).toEqual(bent);
      // The form stays while the shapes move, and one command brings the automatic route back.
      run(moveBy(editor.deck, ["b"], 500000, 300000));
      expect(corners()[1]!.x).toBe(2400000);
      run(resetConnectorRoute(current(), editor.deck));
      expect(current().routing).toBe("auto");
      expect(connectorKind(current())).toBe(to);
      expect(corners()[1]!.x).toBe(2250000);
      expect(resetConnectorRoute(current(), editor.deck)).toEqual([]);
    },
  );

  it("gives an elbow with six segments or more an automatic route when it becomes a curve", () => {
    const { editor, run, current, corners } = joined("elbow");
    const automatic = corners();
    run(insertConnectorSegmentDetour(current(), 0, { x: 0, y: -400000 }));
    expect(corners()).toHaveLength(8);
    run(setConnectorKind(editor.deck, current(), "curved"));
    expect(current().routing).toBe("auto");
    expect(corners()).toEqual(automatic);
  });

  it.each(["curvedConnector2", "curvedConnector3", "curvedConnector4", "curvedConnector5"] as const)(
    "takes the form of an imported %s over into an elbow and back",
    (geometry) => {
      const adjustments = Object.fromEntries(
        [20000, 30000, 40000].slice(0, Number(geometry.at(-1)) - 2).map((value, i) => [`adj${i + 1}`, value]),
      );
      const deck = createEmptyDeck();
      const curve = createShape(
        "c",
        geometry,
        { ...createFrame(0, 0, 2000000, 1000000), rot: 5400000, flipV: true },
        { fill: { kind: "none" }, adjustments },
      );
      deck.slides.push(createSlide("s", [curve]));
      const editor = new Editor(deck);
      const corners = connectorPathPoints(curve);
      expect(editor.transact({ operations: setConnectorKind(editor.deck, curve, "elbow") }).ok).toBe(true);
      expect(connectorKind(line(editor.deck))).toBe("elbow");
      expect(connectorPathPoints(line(editor.deck))).toEqual(corners);
      expect(editor.transact({ operations: setConnectorKind(editor.deck, line(editor.deck), "curved") }).ok).toBe(true);
      expect(line(editor.deck)).toEqual(curve);
    },
  );

  it("draws a free curve as an S whose bend can be moved, and an aligned one straight", () => {
    const deck = createEmptyDeck();
    deck.slides.push(
      createSlide("s", [
        createLine("c", { x: 1000000, y: 1000000 }, { x: 5000000, y: 3000000 }),
        createLine("flat", { x: 1000000, y: 5000000 }, { x: 5000000, y: 5000000 }),
      ]),
    );
    const editor = new Editor(deck);
    const [c, flat] = deck.slides[0]!.elements as ShapeElement[];
    expect(editor.transact({ operations: [c!, flat!].flatMap((el) => setConnectorKind(deck, el, "curved")) }).ok).toBe(true);
    const [curve, straight] = editor.deck.slides[0]!.elements as ShapeElement[];
    expect(connectorPathPoints(curve!).map(({ x, y }) => [x / 1e6, y / 1e6])).toEqual([
      [1, 1],
      [3, 1],
      [3, 3],
      [5, 3],
    ]);
    expect(shapeAdjustmentHandles(curve!)).toHaveLength(1);
    expect(shapeOutline(straight!).paths[0]!.d).toBe("M 0 0 L 4000000 0");
  });

  it.each(["start", "end"] as const)("leaves the side of the one shape that holds the %s of a curve", (end) => {
    const deck = createEmptyDeck();
    const at = { x: 1000000, y: 1500000 },
      free = { x: 4000000, y: 4000000 };
    deck.slides.push(
      createSlide("s", [
        createShape("a", "rect", createFrame(500000, 500000, 1000000, 1000000)),
        createLine("c", end === "start" ? at : free, end === "start" ? free : at, {
          connections: { [end]: { elementId: "a", side: "bottom" } },
        }),
      ]),
    );
    const editor = new Editor(deck);
    expect(editor.transact({ operations: setConnectorKind(deck, line(deck), "curved") }).ok).toBe(true);
    const corners = connectorPathPoints(line(editor.deck));
    expect(corners).toHaveLength(4);
    const [first, second] = end === "start" ? corners : corners.toReversed();
    expect([first, second]).toEqual([at, { x: 1000000, y: 2750000 }]);
  });

  it("refuses a curve with more bends than a preset has, or with the routing of an elbow", () => {
    const { editor, run, current } = joined("elbow");
    run(insertConnectorSegmentDetour(current(), 0, { x: 0, y: -400000 }));
    const { frame, connectorPath } = current();
    for (const props of [
      { geometry: "curvedConnector3", routing: null, frame, connectorPath },
      { geometry: "curvedConnector3", routing: "elbow" },
    ] as const) {
      const before = editor.deck;
      expect(editor.transact({ operations: [{ type: "setElementProps", elementId: "c", props: { ...props } as never }] }).ok).toBe(false);
      expect(editor.deck).toBe(before);
    }
  });
});

function withoutConnections({ connections: _, ...shape }: Omit<ShapeElement, "connections"> & { connections?: undefined }): ShapeElement {
  return shape;
}
