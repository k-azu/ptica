import type { Frame } from "./drawing-view.ts";
import { frameVectorToParent, localRectFrame } from "./geometry.ts";

export type ResizeDirection = "nw" | "n" | "ne" | "e" | "se" | "s" | "sw" | "w";

/** Which way an edge or a corner lies from the center: -1, 0 or 1 for each axis. */
export function directionSigns(direction: ResizeDirection): { x: -1 | 0 | 1; y: -1 | 0 | 1 } {
  return {
    x: direction.includes("w") ? -1 : direction.includes("e") ? 1 : 0,
    y: direction.includes("n") ? -1 : direction.includes("s") ? 1 : 0,
  };
}

/** The middle of an edge, or a corner, of a frame after it flips and rotates, in EMU. */
export function resizeHandlePoint(frame: Frame, direction: ResizeDirection): { x: number; y: number } {
  const sign = directionSigns(direction);
  const offset = frameVectorToParent(frame, { x: (sign.x * frame.cx) / 2, y: (sign.y * frame.cy) / 2 });
  return { x: frame.x + frame.cx / 2 + offset.x, y: frame.y + frame.cy / 2 + offset.y };
}

/**
 * How many times larger a frame gets when its edge or corner moves by a displacement along the frame's own axes, for a
 * resize that keeps the ratio. The smaller side keeps at least 1 EMU.
 */
export function resizeFactor(frame: Pick<Frame, "cx" | "cy">, direction: ResizeDirection, dx: number, dy: number): number {
  const sign = directionSigns(direction),
    x = sign.x * frame.cx,
    y = sign.y * frame.cy;
  const smallest = Math.min(...[frame.cx, frame.cy].filter((side) => side > 0));
  return Math.max(1 / smallest, 1 + (dx * x + dy * y) / (x * x + y * y || 1));
}

/**
 * Moves an edge or a corner of a frame by a displacement along the frame's own axes. The opposite edge or corner stays
 * where it is. With `keepRatio`, the other side follows, from both of its ends when an edge moves.
 */
export function resizeFrame(frame: Frame, direction: ResizeDirection, dx: number, dy: number, keepRatio = false): Frame {
  const sign = directionSigns(direction);
  const factor = keepRatio ? resizeFactor(frame, direction, dx, dy) : 1;
  const side = (size: number, moved: number) =>
    keepRatio ? (size ? Math.max(1, Math.round(size * factor)) : 0) : Math.max(1, Math.round(size + moved));
  const cx = side(frame.cx, sign.x * dx),
    cy = side(frame.cy, sign.y * dy);
  const start = (toward: number, size: number, next: number) => (toward < 0 ? size - next : toward || !keepRatio ? 0 : (size - next) / 2);
  return localRectFrame(frame, { x: start(sign.x, frame.cx, cx), y: start(sign.y, frame.cy, cy), cx, cy });
}
