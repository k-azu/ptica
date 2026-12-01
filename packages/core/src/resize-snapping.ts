import { locateElement, OperationError } from "./apply.ts";
import type { Deck, Frame } from "./drawing-view.ts";
import { visualBounds } from "./geometry.ts";
import { resizeImage } from "./image.ts";
import { resizeShape } from "./object-commands.ts";
import type { SnapGuide } from "./snapping.ts";

export type ResizeDirection = "nw" | "n" | "ne" | "e" | "se" | "s" | "sw" | "w";

/** 回転・反転を適用した、リサイズする辺の中央または角の座標（EMU）。 */
export function resizeHandlePoint(frame: Frame, direction: ResizeDirection): { x: number; y: number } {
  const sx = direction.includes("w") ? -1 : direction.includes("e") ? 1 : 0;
  const sy = direction.includes("n") ? -1 : direction.includes("s") ? 1 : 0;
  const offset = toWorld(frame, (sx * frame.cx) / 2, (sy * frame.cy) / 2);
  return { x: frame.x + frame.cx / 2 + offset.x, y: frame.y + frame.cy / 2 + offset.y };
}

function toWorld(f: Frame, x: number, y: number) {
  const rad = (f.rot / 60000) * (Math.PI / 180);
  const a = x * (f.flipH ? -1 : 1),
    b = y * (f.flipV ? -1 : 1);
  return { x: a * Math.cos(rad) - b * Math.sin(rad), y: a * Math.sin(rad) + b * Math.cos(rad) };
}

/** ローカル座標のリサイズ量を補正する。対向辺・対角と、画像・グループの縦横比を保つ。 */
export function snapResize(
  deck: Deck,
  id: string,
  direction: ResizeDirection,
  dx: number,
  dy: number,
  tolerance: number,
): { dx: number; dy: number; guides: SnapGuide[] } {
  if (!/^(nw|n|ne|e|se|s|sw|w)$/.test(direction) || ![dx, dy, tolerance].every(Number.isFinite) || tolerance < 0)
    throw new OperationError("invalid-snap", "Supply an edge or corner, finite displacement, and a nonnegative tolerance.");
  const loc = locateElement(deck, id);
  if (!loc || loc.parentId !== null) throw new OperationError("invalid-target", "Select a top-level slide element.");
  const el = loc.element,
    f = el.frame;
  const proportional = el.type === "image" || el.type === "group";
  const sx = direction.includes("w") ? -1 : direction.includes("e") ? 1 : 0;
  const sy = direction.includes("n") ? -1 : direction.includes("s") ? 1 : 0;
  if (proportional && (!sx || !sy)) throw new OperationError("invalid-target", "Select a corner for images and groups.");
  if (proportional && (f.cx <= 0 || f.cy <= 0))
    throw new OperationError("invalid-target", "Cannot proportionally resize an element with zero dimensions.");
  const resize = (x: number, y: number): Frame => {
    const op = proportional ? resizeImage(el, direction as "nw" | "ne" | "sw" | "se", x, y)[0]! : resizeShape(el, direction, x, y)[0]!;
    if (op.type !== "setElementProps" || !op.props.frame) throw new OperationError("invalid-snap", "Resized frame not found.");
    return op.props.frame;
  };
  const raw = resize(dx, dy),
    point = resizeHandlePoint(raw, direction);
  const targets = [
    { x: 0, y: 0, ...deck.slideSize },
    ...deck.slides[loc.slideIndex]!.elements.filter((e) => e.id !== id).map(visualBounds),
  ];
  const positions = (axis: "x" | "y") =>
    targets.flatMap((b) => [0, 0.5, 1].map((n) => Math.round(b[axis] + n * b[axis === "x" ? "cx" : "cy"])));
  const guides: SnapGuide[] = [];
  let correction = { x: 0, y: 0 };
  if (sx && sy && !proportional) {
    for (const axis of ["x", "y"] as const) {
      let distance = Infinity;
      let chosen: SnapGuide | undefined;
      for (const position of positions(axis)) {
        const delta = position - point[axis];
        if (Math.abs(delta) <= tolerance && Math.abs(delta) < distance) {
          distance = Math.abs(delta);
          correction[axis] = delta;
          chosen = { axis, position };
        }
      }
      if (chosen) guides.push(chosen);
    }
  } else {
    // 辺は法線上、比例拡縮は対角線上しか動けない。ガイドまでの実際の移動距離で候補を選ぶ。
    const vector = toWorld(f, proportional ? sx * f.cx : sx, proportional ? sy * f.cy : sy);
    const length = Math.hypot(vector.x, vector.y);
    let distance = Infinity;
    let chosen: SnapGuide | undefined;
    for (const axis of ["x", "y"] as const) {
      if (Math.abs(vector[axis]) < length * 1e-10) continue;
      for (const position of positions(axis)) {
        const factor = (position - point[axis]) / vector[axis];
        const travel = Math.abs(factor) * length;
        if (travel <= tolerance && travel < distance) {
          distance = travel;
          correction = { x: vector.x * factor, y: vector.y * factor };
          chosen = { axis, position };
        }
      }
    }
    if (chosen) guides.push(chosen);
  }
  if (!guides.length) return { dx, dy, guides: [] };
  const rad = (f.rot / 60000) * (Math.PI / 180);
  const x = sx * (raw.cx - f.cx) + (correction.x * Math.cos(rad) + correction.y * Math.sin(rad)) * (f.flipH ? -1 : 1);
  const y = sy * (raw.cy - f.cy) + (-correction.x * Math.sin(rad) + correction.y * Math.cos(rad)) * (f.flipV ? -1 : 1);
  const final = resizeHandlePoint(resize(x, y), direction);
  // 最小寸法や整数丸めで届かなかった線は、吸着したと表示しない。
  const matched = guides.filter((g) => Math.abs(final[g.axis] - g.position) <= 1);
  return matched.length ? { dx: x, dy: y, guides: matched } : { dx, dy, guides: [] };
}
