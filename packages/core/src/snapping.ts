import { locateElement, OperationError } from "./apply.ts";
import type { Deck } from "./drawing-view.ts";
import { type Rect, visualBounds } from "./geometry.ts";

export interface SnapGuide {
  axis: "x" | "y";
  position: number;
}
/** 同じスライドの直下の選択集合を一体として、他要素とスライドの辺・中央へ寄せる。 */
/** 座標をグリッドへ寄せる。グリッドはルーラーと同じくスライドの中央を原点にする。 */
export function snapToGrid(value: number, center: number, spacing: number): number {
  return Math.round(center + Math.round((value - center) / spacing) * spacing);
}

export function snapMove(
  deck: Deck,
  ids: string[],
  dx: number,
  dy: number,
  tolerance: number,
): { dx: number; dy: number; guides: SnapGuide[] } {
  if (![dx, dy, tolerance].every(Number.isFinite) || tolerance < 0)
    throw new OperationError("invalid-snap", "Supply a finite displacement and a nonnegative tolerance.");
  const selected = [...new Set(ids)].map((id) => locateElement(deck, id));
  const first = selected[0];
  if (!first || selected.some((loc) => !loc || loc.parentId !== null || loc.slideIndex !== first.slideIndex))
    throw new OperationError("invalid-target", "Select top-level elements on the same slide.");
  const boxes = selected.map((loc) => visualBounds(loc!.element));
  const x = Math.min(...boxes.map((b) => b.x)),
    y = Math.min(...boxes.map((b) => b.y));
  const box = { x, y, cx: Math.max(...boxes.map((b) => b.x + b.cx)) - x, cy: Math.max(...boxes.map((b) => b.y + b.cy)) - y };
  const targets: Rect[] = [
    { x: 0, y: 0, ...deck.slideSize },
    ...deck.slides[first.slideIndex]!.elements.filter((e) => !ids.includes(e.id)).map(visualBounds),
  ];
  const guides: SnapGuide[] = [];
  const snap = (axis: "x" | "y", delta: number): number => {
    const size = axis === "x" ? "cx" : "cy";
    let distance = Infinity,
      correction = 0,
      position = 0;
    for (const target of targets)
      for (const edge of [0, 0.5, 1])
        for (const anchor of [0, 0.5, 1]) {
          const p = target[axis] + target[size] * edge;
          const d = p - (box[axis] + box[size] * anchor + delta);
          if (Math.abs(d) <= tolerance && Math.abs(d) < distance) {
            distance = Math.abs(d);
            correction = d;
            position = p;
          }
        }
    if (distance !== Infinity) guides.push({ axis, position: Math.round(position) });
    return Math.round(delta + correction);
  };
  return { dx: snap("x", dx), dy: snap("y", dy), guides };
}
