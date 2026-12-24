import {
  autoFitTextBox,
  createEmptyDeck,
  createFrame,
  createGroup,
  createImage,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  cropImageEdge,
  type Deck,
  degrees,
  type Frame,
  lineEndpoints,
  moveLineEnd,
  type Operation,
  type ResizeDirection,
  resetConnectorRoute,
  resizeHandlePoint,
  resizeImage,
  resizeShape,
  rotateElement,
  type ShapeElement,
  type SlideElement,
  setElementFrame,
  snapResize,
  ungroupElements,
  visualBounds,
} from "@ptica/core/engine";
import { describe, expect, it } from "vitest";

// Odd sizes put the center on a half EMU, where rounding is most likely to drift.
const FRAMES: Frame[] = [0, 30, 90, 135, 270].flatMap((angle) =>
  [
    [false, false],
    [true, false],
    [false, true],
    [true, true],
  ].map(([flipH, flipV]) => ({ ...createFrame(1000003, 2000001, 400001, 200003), rot: degrees(angle), flipH: flipH!, flipV: flipV! })),
);
const label = (f: Frame) => `${f.rot / 60000}deg${f.flipH ? " flipH" : ""}${f.flipV ? " flipV" : ""}`;
const OPPOSITE = { nw: "se", n: "s", ne: "sw", e: "w", se: "nw", s: "n", sw: "ne", w: "e" } as const;

function expectNear(actual: { x: number; y: number }, expected: { x: number; y: number }, tolerance = 1) {
  expect(Math.abs(actual.x - expected.x), `x ${actual.x} vs ${expected.x}`).toBeLessThanOrEqual(tolerance);
  expect(Math.abs(actual.y - expected.y), `y ${actual.y} vs ${expected.y}`).toBeLessThanOrEqual(tolerance);
}
function props(operations: Operation[]) {
  const op = operations[0];
  if (op?.type !== "setElementProps") throw new Error("Expected one setElementProps operation.");
  return op.props;
}
function deckWith(...elements: SlideElement[]): Deck {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", elements));
  return deck;
}
// The slide bounds of a child drawn inside a group with the given frame.
const boundsInGroup = (child: SlideElement, frame: Frame) => visualBounds(createGroup("probe", [child], { frame }));

describe.each(FRAMES.map((f) => [label(f), f] as const))("a frame at %s", (_, frame) => {
  it("keeps the opposite edge or corner in place when a shape is resized", () => {
    for (const direction of Object.keys(OPPOSITE) as ResizeDirection[]) {
      const after = props(resizeShape({ id: "s", frame }, direction, 3001, -2003)).frame!;
      expectNear(resizeHandlePoint(after, OPPOSITE[direction]), resizeHandlePoint(frame, OPPOSITE[direction]));
    }
  });

  it("keeps the opposite corner in place when an image is resized", () => {
    for (const corner of ["nw", "ne", "sw", "se"] as const) {
      const after = props(resizeImage({ id: "i", frame }, corner, 30001, 20003)).frame!;
      expectNear(resizeHandlePoint(after, OPPOSITE[corner]), resizeHandlePoint(frame, OPPOSITE[corner]));
    }
  });

  it("keeps the opposite edge in place when an image is cropped", () => {
    const image = createImage("i", "a", frame, { crop: { left: 1001, top: 2003, right: 3001, bottom: 4003 } });
    const kept = { left: "e", top: "s", right: "w", bottom: "n" } as const;
    for (const edge of ["left", "top", "right", "bottom"] as const) {
      const after = props(cropImageEdge(image, edge, 50001)).frame!;
      expectNear(resizeHandlePoint(after, kept[edge]), resizeHandlePoint(frame, kept[edge]));
    }
  });

  it("keeps every child where it was drawn when a group is ungrouped", () => {
    const shape = createShape("a", "rect", { ...createFrame(900001, 1900003, 300001, 100003), rot: degrees(45), flipH: true });
    const nested = createGroup("n", [createShape("b", "rect", { ...createFrame(1200001, 2100001, 100001, 50001), rot: degrees(90) })], {
      rot: degrees(30),
      flipV: true,
    });
    const deck = deckWith(createGroup("g", [shape, nested], { frame }));
    const inserted = ungroupElements(deck, ["g"]).flatMap((op) => (op.type === "insertElement" ? [op.element] : []));
    expect(inserted.map((e) => e.id)).toEqual(["a", "n"]);
    for (const [before, after] of [
      [shape, inserted[0]!],
      [nested, inserted[1]!],
    ] as const) {
      const was = boundsInGroup(before, frame),
        is = visualBounds(after);
      expectNear(is, was, 2);
      expect(Math.abs(is.cx - was.cx) + Math.abs(is.cy - was.cy)).toBeLessThanOrEqual(2);
      expect(after.frame.rot).toBeGreaterThanOrEqual(0);
      expect(after.frame.rot).toBeLessThan(21600000);
    }
  });

  it("keeps the paragraph's alignment point in place when text resizes its shape", () => {
    const cases = [
      ["left", "top", undefined, "nw"],
      ["right", "bottom", undefined, "se"],
      ["right", "top", undefined, "ne"],
      ["left", "top", "eaVert", "ne"],
    ] as const;
    for (const [align, anchor, vertical, fixed] of cases) {
      const paragraph = createParagraph([createTextRun("text")]);
      paragraph.align = align;
      const body = createTextBody([paragraph], { anchor, autofit: { kind: "resizeShape" }, ...(vertical ? { vertical } : {}) });
      const deck = deckWith(createTextBox("t", frame, body));
      const after = props(autoFitTextBox(deck, "t", () => ({ width: 900001, height: 500003 }))).frame!;
      expect([after.cx, after.cy]).not.toEqual([frame.cx, frame.cy]);
      expectNear(resizeHandlePoint(after, fixed), resizeHandlePoint(frame, fixed));
    }
  });

  it("snaps a resize handle onto a nearby edge in slide coordinates", () => {
    for (const direction of ["se", "e"] as const) {
      const raw = resizeHandlePoint(props(resizeShape({ id: "x", frame }, direction, 3001, 2003)).frame!, direction);
      const target = createShape("t", "rect", createFrame(Math.round(raw.x) + 1000, Math.round(raw.y) + 1000, 10, 10));
      const deck = deckWith(createShape("x", "rect", frame), target);
      const snapped = snapResize(deck, ["x"], direction, 3001, 2003, 5000);
      // The target is near both edges of the corner handle, and an edge handle moves along one line.
      expect(snapped.guides).toHaveLength(direction === "se" ? 2 : 1);
      const point = resizeHandlePoint(props(resizeShape({ id: "x", frame }, direction, snapped.dx, snapped.dy)).frame!, direction);
      for (const guide of snapped.guides) expect(Math.abs(point[guide.axis] - guide.position)).toBeLessThanOrEqual(1);
    }
  });

  it("moves one end of a rotated connector and keeps the other", () => {
    const straight = createShape("l", "bentConnector3", frame, { fill: { kind: "none" } });
    const routed: ShapeElement = {
      ...straight,
      connectorPath: {
        axis: "x",
        width: frame.cx,
        height: frame.cy,
        points: [
          { x: 0, y: 0 },
          { x: 200000, y: 0 },
          { x: 200000, y: frame.cy },
          { x: frame.cx, y: frame.cy },
        ],
      },
    };
    for (const line of [straight, routed]) {
      const before = lineEndpoints(line);
      const target = { x: before.end.x + 300001, y: before.end.y - 200003 };
      const after = lineEndpoints({ ...line, ...props(moveLineEnd(deckWith(line), "l", "end", target, null)) } as ShapeElement);
      expectNear(after.start, before.start);
      expectNear(after.end, target);
    }
  });
});

describe("angles stay in [0, 21600000)", () => {
  const deck = deckWith(createShape("r", "rect", createFrame(0, 0, 100, 100)));
  const rot = (operations: Operation[]) => props(operations).frame!.rot;

  it("normalizes rotation commands", () => {
    expect(rot(rotateElement(deck, "r", -degrees(90)))).toBe(degrees(270));
    expect(rot(rotateElement(deck, "r", 2 * 21600000 + 1.4))).toBe(1);
    expect(rot(rotateElement(deck, "r", -21600000))).toBe(0);
    expect(rot(setElementFrame(deck, "r", { rot: -1 }))).toBe(21599999);
    expect(rot(setElementFrame(deck, "r", { rot: 21600000 }))).toBe(0);
  });

  it("composes a child's rotation with its group's when ungrouping", () => {
    const child = createShape("a", "rect", { ...createFrame(0, 0, 100, 50), rot: degrees(135) });
    const rotOf = (group: SlideElement) => {
      const op = ungroupElements(deckWith(group), ["g"]).find((o) => o.type === "insertElement");
      return op?.type === "insertElement" ? op.element.frame.rot : undefined;
    };
    expect(rotOf(createGroup("g", [child], { rot: degrees(270) }))).toBe(degrees(45));
    expect(rotOf(createGroup("g", [child], { rot: degrees(90), flipH: true }))).toBe(degrees(315));
  });

  it("turns a vertical straight connector a quarter turn past 360 degrees", () => {
    const line = createShape(
      "l",
      "line",
      { ...createFrame(0, 0, 1000, 0), rot: degrees(270) },
      { fill: { kind: "none" }, routing: "elbow" },
    );
    line.connectorPath = {
      axis: "y",
      width: 1000,
      height: 1,
      points: [
        { x: 0, y: 0 },
        { x: 1000, y: 0 },
      ],
    };
    // 270 degrees plus a quarter turn wraps to 0, so the connector loses its rotation instead of reaching 360 degrees.
    expect(props(resetConnectorRoute(line)).frame!.rot).toBe(0);
  });
});
