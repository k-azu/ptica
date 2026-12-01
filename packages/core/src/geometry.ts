import type { Frame, SlideElement } from "./drawing-view.ts";

/** 回転を含まない、軸に平行な矩形。 */
export interface Rect {
  x: number;
  y: number;
  cx: number;
  cy: number;
}

/** 回転・反転を適用する前の矩形（frame の位置と大きさ）。要素はこの矩形の中心を軸に回転する。 */
export function localBounds(el: SlideElement): Rect {
  return { x: el.frame.x, y: el.frame.y, cx: el.frame.cx, cy: el.frame.cy };
}

/** 回転・反転後の要素の枠の外接矩形。グループは子の枠から求め、値は最後に整数に丸める。 */
export function visualBounds(el: SlideElement): Rect {
  const points = visualPoints(el);
  if (!points.length) return { x: 0, y: 0, cx: 0, cy: 0 };
  const x = Math.round(Math.min(...points.map((p) => p.x))) + 0;
  const y = Math.round(Math.min(...points.map((p) => p.y))) + 0;
  const right = Math.round(Math.max(...points.map((p) => p.x)));
  const bottom = Math.round(Math.max(...points.map((p) => p.y)));
  return { x, y, cx: right - x, cy: bottom - y };
}

/** グループの子の見た目の外接矩形を合わせたもの（グループを作るとき・子に合わせ直すときに使う）。 */
export function childrenBounds(el: Extract<SlideElement, { type: "group" }>): Rect {
  return union(el.children.map(visualBounds));
}

/** グループの frame。 */
export function groupFrame(el: Extract<SlideElement, { type: "group" }>): Frame {
  return el.frame;
}

interface Point {
  x: number;
  y: number;
}

function visualPoints(el: SlideElement): Point[] {
  const f = el.frame;
  // 途中で外接矩形にすると、入れ子の回転ごとに空白まで広がるため、頂点のまま変換する。
  const points =
    el.type === "group"
      ? el.children.flatMap(visualPoints)
      : [
          { x: f.x, y: f.y },
          { x: f.x + f.cx, y: f.y },
          { x: f.x + f.cx, y: f.y + f.cy },
          { x: f.x, y: f.y + f.cy },
        ];
  const rad = (f.rot / 60000) * (Math.PI / 180);
  const cos = Math.cos(rad);
  const sin = Math.sin(rad);
  const centerX = f.x + f.cx / 2;
  const centerY = f.y + f.cy / 2;
  return points.map((p) => {
    const dx = (p.x - centerX) * (f.flipH ? -1 : 1);
    const dy = (p.y - centerY) * (f.flipV ? -1 : 1);
    return { x: centerX + dx * cos - dy * sin, y: centerY + dx * sin + dy * cos };
  });
}

function union(rects: Rect[]): Rect {
  if (rects.length === 0) return { x: 0, y: 0, cx: 0, cy: 0 };
  const x = Math.min(...rects.map((r) => r.x));
  const y = Math.min(...rects.map((r) => r.y));
  const right = Math.max(...rects.map((r) => r.x + r.cx));
  const bottom = Math.max(...rects.map((r) => r.y + r.cy));
  return { x, y, cx: right - x, cy: bottom - y };
}
