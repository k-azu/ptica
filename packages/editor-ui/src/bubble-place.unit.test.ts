import { describe, expect, test } from "vitest";
import { type Box, type BubbleSurroundings, placeBubble, placePopover, type Size, shownControls, staysPlaced } from "./bubble-place.ts";

const SIZE: Size = { width: 300, height: 38 };
const AREA: Box = { left: 0, top: 0, right: 1000, bottom: 700 };
const box = (left: number, top: number, width: number, height: number): Box => ({ left, top, right: left + width, bottom: top + height });
const around = (center: { x: number; y: number }, radius: number): Box => box(center.x - radius, center.y - radius, 2 * radius, 2 * radius);

/**
 * What the screen shows around a selected rectangle: its handles, and the rotate handle 20px out from its top edge. The
 * box of its text on the screen is there when the text runs out of it.
 */
function selected(
  frame: Box,
  {
    degrees = 0,
    turns = true,
    covers = [] as Box[],
    area = AREA,
    text,
  }: Partial<BubbleSurroundings> & { degrees?: number; text?: Box } = {},
): BubbleSurroundings {
  const angle = (degrees * Math.PI) / 180;
  const width = frame.right - frame.left,
    height = frame.bottom - frame.top;
  const middle = { x: (frame.left + frame.right) / 2, y: (frame.top + frame.bottom) / 2 };
  const point = (x: number, y: number) => ({
    x: middle.x + x * Math.cos(angle) - y * Math.sin(angle),
    y: middle.y + x * Math.sin(angle) + y * Math.cos(angle),
  });
  const handles = [-0.5, 0, 0.5].flatMap((x) => [-0.5, 0, 0.5].filter((y) => x || y).map((y) => around(point(x * width, y * height), 5)));
  const corners = [-0.5, 0.5].flatMap((x) => [-0.5, 0.5].map((y) => point(x * width, y * height)));
  const turned = {
    left: Math.min(...corners.map(({ x }) => x)),
    top: Math.min(...corners.map(({ y }) => y)),
    right: Math.max(...corners.map(({ x }) => x)),
    bottom: Math.max(...corners.map(({ y }) => y)),
  };
  return {
    frame: turned,
    shown: {
      left: Math.min(turned.left, text?.left ?? Infinity),
      top: Math.min(turned.top, text?.top ?? Infinity),
      right: Math.max(turned.right, text?.right ?? -Infinity),
      bottom: Math.max(turned.bottom, text?.bottom ?? -Infinity),
    },
    turns,
    ...(turns ? { rotateHandle: around(point(0, -height / 2 - 20), 8) } : {}),
    handles,
    covers,
    area,
  };
}
const placed = (surroundings: BubbleSurroundings, side?: Parameters<typeof placeBubble>[2]) => {
  const place = placeBubble(SIZE, surroundings, side);
  const { frame } = surroundings;
  return {
    side: place.side,
    gap: Math.round(place.side === "below" ? place.top - frame.bottom : frame.top - place.top - SIZE.height),
    center: Math.round(place.left + SIZE.width / 2),
  };
};

describe("the place of the bubble", () => {
  test("goes 12px below what can turn, in the middle", () => {
    expect(placed(selected(box(400, 200, 200, 100)))).toEqual({ side: "below", gap: 12, center: 500 });
  });

  test("leaves a finger the larger areas of the handles, and those of the bands of a table", () => {
    const frame = box(400, 200, 200, 100);
    // An area of 44px reaches 22px out from the frame.
    expect(placed({ ...selected(frame), coarse: true })).toEqual({ side: "below", gap: 34, center: 500 });
    // The bands show up to 16px above the table, and a press hits them up to 50px above it.
    const table = { ...selected(frame, { turns: false }), shown: { ...frame, top: 184 }, coarse: true };
    expect(placed(table)).toEqual({ side: "above", gap: 50, center: 500 });
  });

  test("goes above the rotate handle, 36px from the frame, when the toolbar leaves no room below", () => {
    const area = { ...AREA, bottom: 340 };
    expect(placed(selected(box(400, 200, 200, 100), { area }))).toEqual({ side: "above", gap: 36, center: 500 });
  });

  test("goes 12px above an element that is turned over, whose rotate handle is below", () => {
    expect(placed(selected(box(400, 200, 200, 100), { degrees: 180 }))).toEqual({ side: "above", gap: 12, center: 500 });
  });

  test("goes 12px above what cannot turn, and 12px below it without room above", () => {
    expect(placed(selected(box(400, 200, 200, 100), { turns: false }))).toEqual({ side: "above", gap: 12, center: 500 });
    expect(placed(selected(box(400, 40, 200, 100), { turns: false }))).toEqual({ side: "below", gap: 12, center: 500 });
  });

  test("keeps the same distance from text that runs out of the frame, on every edge", () => {
    const frame = box(400, 200, 200, 100);
    const place = (text: Box, options = {}) => {
      const { left, top, side } = placeBubble(SIZE, selected(frame, { text, ...options }));
      return { side, top, center: left + SIZE.width / 2 };
    };
    expect(place(box(410, 200, 180, 180))).toEqual({ side: "below", top: 392, center: 500 });
    expect(place(box(410, 120, 180, 180))).toEqual({ side: "below", top: 312, center: 500 });
    expect(place(box(410, 240, 390, 20))).toEqual({ side: "below", top: 312, center: 600 });
    // Above, when the toolbar is right below the text, over a rotate handle that the text covers or not.
    const area = { ...AREA, bottom: 400 };
    expect(place(box(410, 200, 180, 180), { area })).toEqual({ side: "above", top: 126, center: 500 });
    expect(place(box(410, 120, 180, 270), { area })).toEqual({ side: "above", top: 70, center: 500 });
    // Turned over, the bubble goes above also where the text runs out past the rotate handle.
    expect(place(box(410, 200, 180, 180), { degrees: 180 })).toEqual({ side: "above", top: 150, center: 500 });
  });

  test("goes 8px outside the button that moves an empty text box", () => {
    const frame = box(400, 200, 200, 30);
    const place = placeBubble(SIZE, { ...selected(frame), moveHandle: box(488, 244, 24, 24) });
    expect(place).toMatchObject({ side: "below", top: 276 });
  });

  test("goes to the top of the visible part when the selection fills it", () => {
    expect(placeBubble(SIZE, selected(box(100, -200, 800, 1200)))).toEqual({ left: 350, top: 8, side: "top" });
  });

  test("goes beside a selection that is as high as the visible part, where the canvas is wide enough", () => {
    expect(placeBubble(SIZE, selected(box(400, -200, 200, 1200)))).toEqual({ left: 92, top: 8, side: "top" });
    expect(placeBubble(SIZE, selected(box(100, -200, 500, 1200)))).toEqual({ left: 608, top: 8, side: "top" });
  });

  test("stays inside the canvas at its side edges", () => {
    expect(placeBubble(SIZE, selected(box(10, 200, 40, 40))).left).toBe(8);
    expect(placeBubble(SIZE, selected(box(950, 200, 40, 40))).left).toBe(692);
  });

  test("moves aside for the search box and a notice", () => {
    const find = box(620, 300, 300, 100);
    expect(placeBubble(SIZE, selected(box(400, 200, 200, 100), { covers: [find] }))).toMatchObject({ side: "below", left: 312 });
    const wide = selected(box(100, -200, 800, 1200), { covers: [box(0, 0, 1000, 60)] });
    expect(placeBubble(SIZE, wide)).toMatchObject({ side: "top", top: 68 });
  });

  test("keeps the distance while the frame grows, and stays above once there was no room below", () => {
    const area = { ...AREA, bottom: 400 };
    const grown = (height: number, side?: "above" | "below") => placed(selected(box(400, 200, 200, height), { area }), side);
    expect(grown(100, "below")).toMatchObject({ side: "below", gap: 12 });
    expect(grown(130, "below")).toMatchObject({ side: "below", gap: 12 });
    expect(grown(150, "below")).toMatchObject({ side: "above", gap: 36 });
    expect(grown(100, "above")).toMatchObject({ side: "above", gap: 36 });
  });

  test("never covers the frame, a handle, the search box or a notice, and gives up only without room", () => {
    // A fixed sequence, so that a failure repeats.
    let seed = 20261224;
    const random = (min: number, max: number) => {
      seed = (seed * 1103515245 + 12345) % 2147483648;
      return min + (seed / 2147483648) * (max - min);
    };
    const hit = (a: Box, b: Box) => a.left < b.right && b.left < a.right && a.top < b.bottom && b.top < a.bottom;
    const sides = { above: 0, below: 0, top: 0 };
    for (let i = 0; i < 4000; i++) {
      const area = { left: 0, top: 0, right: random(330, 1400), bottom: random(160, 900) };
      const size = { width: random(80, area.right - 16), height: 38 };
      const covers = [
        ...(random(0, 1) < 0.4 ? [box(area.right - 300, 8, 292, random(40, 90))] : []),
        ...(random(0, 1) < 0.4 ? [box(area.right / 2 - 150, area.bottom - 60, 300, 44)] : []),
      ];
      const frame = box(random(-200, area.right), random(-200, area.bottom), random(1, 900), random(1, 700));
      const surroundings = selected(frame, { degrees: random(0, 360), turns: random(0, 1) < 0.7, covers, area });
      const previous = ([undefined, "above", "below", "top"] as const)[Math.floor(random(0, 4))];
      const place = placeBubble(size, surroundings, previous);
      const shown = box(place.left, place.top, size.width, size.height);
      const context = JSON.stringify({ i, size, surroundings, previous, place });
      sides[place.side]++;
      const marks = [surroundings.frame, ...surroundings.handles, ...(surroundings.rotateHandle ? [surroundings.rotateHandle] : [])];
      expect(shown.left >= area.left && shown.right <= area.right + 0.001 && shown.top >= area.top, context).toBe(true);
      if (place.side !== "top") {
        expect(shown.bottom <= area.bottom, context).toBe(true);
        expect(
          [...marks, ...covers].some((other) => hit(shown, other)),
          context,
        ).toBe(false);
        continue;
      }
      // Every place right above or below the frame, looked at one by one, is taken.
      const lefts = Array.from({ length: Math.floor(area.right - 16 - size.width) + 1 }, (_, x) => 8 + x);
      const { frame: shownFrame, rotateHandle } = surroundings;
      const rows = [
        Math.min(shownFrame.top - 12, (rotateHandle?.top ?? Infinity) - 8) - size.height,
        Math.max(shownFrame.bottom + 12, (rotateHandle?.bottom ?? -Infinity) + 8),
      ].filter((top) => top >= 8 && top + size.height <= area.bottom - 8);
      const room = rows.some((top) =>
        lefts.some((left) => !covers.some((cover) => hit(box(left - 8, top - 8, size.width + 16, size.height + 16), cover))),
      );
      expect(room, context).toBe(false);
    }
    expect(Math.min(...Object.values(sides))).toBeGreaterThan(100);
  });
});

describe("a change of the selection", () => {
  const frame = box(400, 200, 200, 100);
  const place = placeBubble(SIZE, selected(frame));
  const stays = (next: Box, options = {}) => staysPlaced(place, SIZE, selected(next, options), frame);

  test("leaves the bubble where it is when only the format changed", () => {
    expect(stays(frame)).toBe(true);
    expect(stays(box(400, 200, 200, 80))).toBe(true);
    expect(stays(box(400, 200, 240, 104))).toBe(true);
  });

  test("moves the bubble that it would reach, or that it left far away", () => {
    expect(stays(box(400, 200, 200, 140))).toBe(false);
    expect(stays(box(400, 200, 200, 20))).toBe(false);
  });

  test("leaves the bubble where it is when the text runs out on another side, unless it reaches the bubble", () => {
    const left = selected(frame, { text: box(300, 240, 300, 20) });
    const right = selected(frame, { text: box(400, 240, 300, 20) });
    expect(staysPlaced(placeBubble(SIZE, left), SIZE, right, frame)).toBe(true);
    expect(stays(frame, { text: box(400, 200, 200, 110) })).toBe(true);
    expect(stays(frame, { text: box(400, 200, 200, 130) })).toBe(false);
  });

  test("takes the bubble along when the element moved", () => {
    expect(stays(box(420, 200, 200, 100))).toBe(false);
  });

  test("moves the bubble out of the way of a notice", () => {
    expect(stays(frame, { covers: [box(300, 300, 400, 44)] })).toBe(false);
  });
});

describe("the place of a popover", () => {
  const bubble = box(350, 312, 300, 38);
  const button = box(400, 317, 28, 28);
  const popover = { width: 240, height: 200 };

  test("opens below the bubble, at its button", () => {
    expect(placePopover(popover, { button, bubble, area: AREA })).toEqual({ left: 400, top: 354 });
  });

  test("opens above without room below", () => {
    const low = { button: box(400, 605, 28, 28), bubble: box(350, 600, 300, 38), area: AREA };
    expect(placePopover(popover, low)).toEqual({ left: 400, top: 396 });
  });

  test("moves aside from the selection under the bubble, and stays at the bubble", () => {
    const over = { button, bubble, area: AREA };
    expect(placePopover(popover, { ...over, frame: box(460, 362, 80, 80) })).toEqual({ left: 548, top: 354 });
    // A selection wider than the bubble cannot be avoided, so the popover stays at its button.
    expect(placePopover(popover, { ...over, frame: box(0, 362, 1000, 300) })).toEqual({ left: 400, top: 354 });
  });

  test("goes beside the bubble without room on either side, over neither it nor the button", () => {
    const tall = { width: 200, height: 420 };
    // Below it would end at 774 of 700, and above it would start at -112.
    expect(placePopover(tall, { button, bubble, area: AREA })).toEqual({ left: 654, top: 272 });
    const right = { button: box(900, 317, 28, 28), bubble: box(692, 312, 300, 38), area: AREA };
    expect(placePopover(tall, right)).toEqual({ left: 488, top: 272 });
    // A bubble as wide as the window leaves only its button clear.
    const wide = { button: box(20, 317, 28, 28), bubble: box(8, 312, 984, 38), area: AREA };
    expect(placePopover(tall, wide)).toEqual({ left: 52, top: 272 });
  });

  test("stays on the screen", () => {
    const edge = { button: box(960, 317, 28, 28), bubble: box(692, 312, 300, 38), area: AREA };
    expect(placePopover(popover, edge)).toEqual({ left: 752, top: 354 });
    expect(placePopover({ width: 240, height: 900 }, { button, bubble, area: AREA }).top).toBe(8);
  });
});

test("the last groups of controls go first, and the main one stays", () => {
  const groups = [[30, 60], [100, 130, 160], [200]];
  expect(shownControls(groups, 40, 240)).toEqual([2, 3, 1]);
  expect(shownControls(groups, 40, 239)).toEqual([2, 3, 0]);
  expect(shownControls(groups, 40, 199)).toEqual([2, 0, 0]);
  expect(shownControls(groups, 40, 99)).toEqual([1, 0, 0]);
});
