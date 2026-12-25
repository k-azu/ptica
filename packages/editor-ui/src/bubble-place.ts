// Where the bubble of the selection and its popovers go, and which of its controls fit. All numbers are CSS px on the screen.

export interface Box {
  readonly left: number;
  readonly top: number;
  readonly right: number;
  readonly bottom: number;
}
export interface Size {
  readonly width: number;
  readonly height: number;
}

/** "top" is the top of the visible part of the canvas, for a selection that leaves room neither above nor below. */
type BubbleSide = "above" | "below" | "top";
export interface BubblePlace {
  readonly left: number;
  readonly top: number;
  readonly side: BubbleSide;
}

export interface BubbleSurroundings {
  /** The box around the selection as it shows, turned or not. */
  readonly frame: Box;
  /** The frame together with the text that runs out of it, which the bubble keeps clear of. */
  readonly shown: Box;
  /** Whether the selection can turn. Then the bubble goes below, since the rotate handle is above. */
  readonly turns: boolean;
  readonly rotateHandle?: Box | undefined;
  /** The button under an empty text box that moves it. */
  readonly moveHandle?: Box | undefined;
  /** The other handles, which can lie outside the frame. */
  readonly handles: readonly Box[];
  /** What the bubble never covers: the search box and a notice. */
  readonly covers: readonly Box[];
  /** The part of the canvas that shows, down to the toolbar at its foot. */
  readonly area: Box;
  /** Whether fingers press the handles, which have larger areas around the same marks. */
  readonly coarse?: boolean;
}

/**
 * Between the frame and the bubble, and between a handle outside the frame and the bubble. The areas that a press on a
 * handle can hit end within them, and for a finger also those of the bands of a table.
 */
const gaps = (coarse = false) => (coarse ? { frame: 34, handle: 28 } : { frame: 12, handle: 8 });
/** To the edges of the canvas, the toolbar, the search box and a notice. */
export const EDGE_GAP = 8;
/** How far the bubble may be from the selection after a change of format before it follows. */
const NEAR = 48;

const overlaps = (a: Box, b: Box, gap = 0): boolean =>
  a.left < b.right + gap && b.left < a.right + gap && a.top < b.bottom + gap && b.top < a.bottom + gap;
const boxAt = (left: number, top: number, { width, height }: Size): Box => ({ left, top, right: left + width, bottom: top + height });
/** The number nearest to the wanted one between two limits, or the lower limit when they leave no room. */
const within = (value: number, min: number, max: number): number => Math.max(min, Math.min(value, max));

/** The left edge nearest to the wanted one at which a box of this size covers none of the blockers. */
function clearLeft(wanted: number, top: number, size: Size, area: Box, blockers: readonly Box[]): number | undefined {
  const min = area.left + EDGE_GAP,
    max = Math.max(min, area.right - EDGE_GAP - size.width);
  const start = within(wanted, min, max);
  return [start, ...blockers.flatMap((box) => [box.left - EDGE_GAP - size.width, box.right + EDGE_GAP])]
    .filter((left) => left >= min && left <= max && !blockers.some((box) => overlaps(boxAt(left, top, size), box, EDGE_GAP)))
    .toSorted((a, b) => Math.abs(a - start) - Math.abs(b - start))[0];
}

/**
 * Places the bubble at the selection. It goes below what can turn and above what cannot, on the other side when the
 * rotate handle is there or there is no room, and at the top of the visible part when neither side has room. `side` is
 * the side it had so far, which it keeps while there is room.
 */
export function placeBubble(size: Size, around: BubbleSurroundings, side?: BubbleSide): BubblePlace {
  const { frame, shown, rotateHandle, moveHandle, handles, covers, area, coarse } = around;
  const gap = gaps(coarse);
  const tops = {
    above: Math.min(shown.top - gap.frame, (rotateHandle?.top ?? Infinity) - gap.handle) - size.height,
    below: Math.max(
      shown.bottom + gap.frame,
      (rotateHandle?.bottom ?? -Infinity) + gap.handle,
      (moveHandle?.bottom ?? -Infinity) + gap.handle,
    ),
  };
  const below = around.turns && !(rotateHandle && rotateHandle.bottom > frame.bottom);
  const usual = below ? (["below", "above"] as const) : (["above", "below"] as const);
  const sides = side === "above" || side === "below" ? [side, ...usual.filter((other) => other !== side)] : usual;
  const open = sides.filter(
    (candidate) => tops[candidate] >= area.top + EDGE_GAP && tops[candidate] + size.height <= area.bottom - EDGE_GAP,
  );
  const wanted = (shown.left + shown.right - size.width) / 2;
  const marks = [...handles, ...(rotateHandle ? [rotateHandle] : []), ...(moveHandle ? [moveHandle] : [])];
  // Right at the selection first. Only when a handle is in the way on both sides, beside that handle.
  for (const candidate of open) {
    const top = tops[candidate];
    const left = clearLeft(wanted, top, size, area, covers);
    if (left !== undefined && !marks.some((mark) => overlaps(boxAt(left, top, size), mark))) return { left, top, side: candidate };
  }
  for (const candidate of open) {
    const left = clearLeft(wanted, tops[candidate], size, area, [...covers, ...marks]);
    if (left !== undefined) return { left, top: tops[candidate], side: candidate };
  }
  const start = area.top + EDGE_GAP;
  const rows = [start, ...covers.map((box) => box.bottom + EDGE_GAP).filter((top) => top > start)].toSorted((a, b) => a - b);
  // Beside the selection when the canvas is wide enough, so that what is written there stays legible.
  for (const blockers of [[...covers, ...marks, shown], [...covers, ...marks], covers])
    for (const top of rows) {
      if (top + size.height > area.bottom - EDGE_GAP) continue;
      const left = clearLeft(wanted, top, size, area, blockers);
      if (left !== undefined) return { left, top, side: "top" };
    }
  return { left: within(wanted, area.left + EDGE_GAP, area.right - EDGE_GAP - size.width), top: start, side: "top" };
}

/**
 * Whether the bubble can stay where it is after a change of the selection, such as a larger font, so that it does not move
 * away under the pointer. It follows what moved. It also moves when it would cover the selection, or be far from it.
 * `before` is the frame that it was placed for.
 */
export function staysPlaced(place: BubblePlace, size: Size, around: BubbleSurroundings, before: Box): boolean {
  const { frame, shown, rotateHandle, moveHandle, handles, covers, area } = around;
  const width = (box: Box) => box.right - box.left,
    height = (box: Box) => box.bottom - box.top;
  const same = (a: number, b: number) => Math.abs(a - b) < 1;
  if (
    same(width(frame), width(before)) &&
    same(height(frame), height(before)) &&
    !(same(frame.left, before.left) && same(frame.top, before.top))
  )
    return false;
  const box = boxAt(place.left, place.top, size);
  if (box.left < area.left || box.right > area.right || box.top < area.top || box.bottom > area.bottom) return false;
  if (covers.some((cover) => overlaps(box, cover))) return false;
  // At the top of the visible part it covers the selection because there is no other room. Look for room again.
  if (place.side === "top") return false;
  const marks = [shown, ...handles, ...(rotateHandle ? [rotateHandle] : []), ...(moveHandle ? [moveHandle] : [])];
  return !marks.some((mark) => overlaps(box, mark)) && overlaps(box, shown, NEAR);
}

/**
 * Places the popover of a button in the bubble: below the bubble, or above it when there is no room below, or beside it
 * when there is room on neither side. It moves sideways to cover as little of the selection as it can while it stays at
 * the bubble.
 */
export function placePopover(
  size: Size,
  at: { button: Box; bubble: Box; frame?: Box | undefined; area: Box },
): { left: number; top: number } {
  const { button, bubble, frame, area } = at;
  const gap = 4,
    held = 28;
  const below = bubble.bottom + gap,
    above = bubble.top - gap - size.height;
  const last = Math.max(area.top + EDGE_GAP, area.bottom - EDGE_GAP - size.height);
  const beside = below > last && above < area.top + EDGE_GAP;
  const top = beside ? Math.min(below, last) : below <= last ? below : above;
  const min = area.left + EDGE_GAP,
    max = Math.max(min, area.right - EDGE_GAP - size.width);
  const reach = (left: number) =>
    within(within(left, Math.min(button.left, bubble.left + held - size.width), Math.max(button.left, bubble.right - held)), min, max);
  const start = reach(button.left);
  const covered = (left: number, box: Box) =>
    Math.max(0, Math.min(left + size.width, box.right) - Math.max(left, box.left)) *
    Math.max(0, Math.min(top + size.height, box.bottom) - Math.max(top, box.top));
  const lefts = [
    start,
    ...(frame ? [reach(frame.left - EDGE_GAP - size.width), reach(frame.right + EDGE_GAP)] : []),
    ...(beside
      ? [bubble, button].flatMap((box) => [box.right + gap, box.left - gap - size.width]).map((left) => within(left, min, max))
      : []),
  ];
  // The bubble counts only beside it: below and above nothing covers it.
  const cost = (left: number) => [covered(left, button), covered(left, bubble), frame ? covered(left, frame) : 0, Math.abs(left - start)];
  const [left] = lefts.toSorted((a, b) => {
    const other = cost(b);
    return cost(a).reduce((order, value, i) => order || value - other[i]!, 0);
  });
  return { left: left!, top };
}

/**
 * How many controls of each group show in a width. `ends` holds, for each group, where each of its controls ends from the
 * start of the bubble, with everything in it shown. `rest` is what always shows after them. The last groups go first, as a
 * whole. The first group is the main one and stays: only a width that cannot hold it alone takes its last controls.
 */
export function shownControls(ends: readonly (readonly number[])[], rest: number, width: number): number[] {
  const last = ends.findLastIndex((group) => (group.at(-1) ?? 0) + rest <= width);
  if (last >= 0) return ends.map((group, i) => (i <= last ? group.length : 0));
  return ends.map((group, i) => (i === 0 ? group.filter((end) => end + rest <= width).length : 0));
}
