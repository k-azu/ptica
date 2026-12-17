import { type Fill, resolveColor, type Theme } from "@ptica/core/engine";
import { gradientStops } from "./gradient-stops.ts";
import { pathGradientGeometry } from "./pattern.ts";

type Gradient = Extract<Fill, { kind: "gradient" }>;
type Point = { x: number; y: number };
interface Patch {
  points: Point[];
  start: Point;
  end: Point;
}
interface Mesh {
  focus: Point[];
  patches: Patch[];
}

/** 単一の閉じた輪郭。軸に沿う楕円弧は弦の誤差0.15px以下で分割し、穴のある複合パスは近似へ戻す。 */
function polygon(d: string): Point[] | undefined {
  const tokens = d.trim().split(/\s+/);
  if (tokens[0] !== "M" || tokens.at(-1) !== "Z") return;
  const points: Point[] = [];
  for (let i = 0; i < tokens.length - 1; ) {
    const command = tokens[i++];
    if (command === "L" || (command === "M" && points.length === 0)) {
      const x = Number(tokens[i++]),
        y = Number(tokens[i++]);
      if (!Number.isFinite(x) || !Number.isFinite(y)) return;
      points.push({ x, y });
    } else if (command === "A" && points.length) {
      let rx = Number(tokens[i++]),
        ry = Number(tokens[i++]);
      const rotation = Number(tokens[i++]),
        large = Number(tokens[i++]),
        sweep = Number(tokens[i++]);
      const x = Number(tokens[i++]),
        y = Number(tokens[i++]);
      if (
        ![rx, ry, rotation, large, sweep, x, y].every(Number.isFinite) ||
        rotation !== 0 ||
        rx <= 0 ||
        ry <= 0 ||
        ![0, 1].includes(large) ||
        ![0, 1].includes(sweep)
      )
        return;
      const from = points.at(-1)!;
      const dx = (from.x - x) / 2,
        dy = (from.y - y) / 2;
      if (dx === 0 && dy === 0) continue;
      const scale = Math.max(1, Math.hypot(dx / rx, dy / ry));
      rx *= scale;
      ry *= scale;
      const length = (dx / rx) ** 2 + (dy / ry) ** 2;
      const factor = (large === sweep ? -1 : 1) * Math.sqrt(Math.max(0, (1 - length) / length));
      const cx = (from.x + x) / 2 + (factor * rx * dy) / ry;
      const cy = (from.y + y) / 2 - (factor * ry * dx) / rx;
      const start = Math.atan2((from.y - cy) / ry, (from.x - cx) / rx);
      let angle = Math.atan2((y - cy) / ry, (x - cx) / rx) - start;
      if (sweep && angle < 0) angle += 2 * Math.PI;
      if (!sweep && angle > 0) angle -= 2 * Math.PI;
      const count = Math.ceil(Math.abs(angle) / (2 * Math.acos(Math.max(-1, 1 - 0.15 / Math.max(rx, ry)))));
      if (!Number.isFinite(count) || points.length + count > 4096) return;
      for (let n = 1; n < count; n++) {
        const a = start + (angle * n) / count;
        points.push({ x: cx + rx * Math.cos(a), y: cy + ry * Math.sin(a) });
      }
      points.push({ x, y });
    } else return;
  }
  const first = points[0],
    last = points.at(-1);
  if (first && last && first.x === last.x && first.y === last.y) points.pop();
  return points.length >= 3 ? points : undefined;
}

function cross(a: Point, b: Point, c: Point): number {
  return (b.x - a.x) * (c.y - a.y) - (b.y - a.y) * (c.x - a.x);
}

/** 同じ色位置の辺(a,b)と、もう一方の色位置の頂点(c)で三角形の色位置を決める。 */
function triangle(a: Point, b: Point, c: Point, edgeAtStart: boolean): Patch | undefined {
  const dx = b.x - a.x,
    dy = b.y - a.y;
  const length2 = dx * dx + dy * dy;
  if (!length2) return;
  const t = ((c.x - a.x) * dx + (c.y - a.y) * dy) / length2;
  const foot = { x: a.x + t * dx, y: a.y + t * dy };
  if (Math.hypot(c.x - foot.x, c.y - foot.y) <= Math.sqrt(length2) * 1e-12) return;
  return { points: [a, b, c], start: edgeAtStart ? foot : c, end: edgeAtStart ? c : foot };
}

function mesh(fill: Gradient, width: number, height: number, d?: string): Mesh | undefined {
  if (!fill.path || width <= 0 || height <= 0) return;
  const f = fill.path.focus;
  // 外部・反転した焦点は辺の交差や重なりを実機で確認するまで従来の近似を使う。
  if ([f.left, f.top, f.right, f.bottom].some((v) => v < 0 || v > 100000) || f.left + f.right > 100000 || f.top + f.bottom > 100000) return;
  const circle = fill.path.kind === "circle" ? pathGradientGeometry(fill.path, width, height) : undefined;
  // 点の焦点はSVGのradialGradientを使う。面・線の焦点は内側の楕円と外側の円を結ぶ。
  if (circle && f.left + f.right === 100000 && f.top + f.bottom === 100000) return;
  const count = circle ? Math.min(4096, Math.max(16, Math.ceil(Math.PI / Math.acos(Math.max(-1, 1 - 0.15 / circle.radius))))) : 0;
  const outer = circle
    ? Array.from({ length: count }, (_, i) => ({
        x: circle.cx + circle.radius * Math.cos((i * 2 * Math.PI) / count),
        y: circle.cy + circle.radius * Math.sin((i * 2 * Math.PI) / count),
      }))
    : fill.path.kind === "shape" && d !== undefined
      ? polygon(d)
      : [
          { x: 0, y: 0 },
          { x: width, y: 0 },
          { x: width, y: height },
          { x: 0, y: height },
        ];
  if (!outer) return;
  const left = Math.min(...outer.map((p) => p.x)),
    top = Math.min(...outer.map((p) => p.y));
  const w = Math.max(...outer.map((p) => p.x)) - left,
    h = Math.max(...outer.map((p) => p.y)) - top;
  if (!w || !h) return;
  // PowerPointの直接PNG出力では、fillToRectの線・面も内側の輪郭として残る。
  // PDF出力はこれを1点に潰すため、画面用の補間基準にはしない。
  const focus = outer.map(({ x, y }) => ({
    x: circle
      ? circle.fx + (x - circle.cx) * (1 - (f.left + f.right) / 100000)
      : left + (w * f.left) / 100000 + (x - left) * (1 - (f.left + f.right) / 100000),
    y: circle
      ? circle.fy + (y - circle.cy) * (1 - (f.top + f.bottom) / 100000)
      : top + (h * f.top) / 100000 + (y - top) * (1 - (f.top + f.bottom) / 100000),
  }));
  const winding = Math.sign(outer.reduce((area, p, i) => area + cross(outer[0]!, p, outer[(i + 1) % outer.length]!), 0));
  if (!winding) return;
  const patches: Patch[] = [];
  for (let i = 0; i < outer.length; i++) {
    const j = (i + 1) % outer.length;
    const first = triangle(outer[i]!, outer[j]!, focus[i]!, false);
    const second = triangle(focus[i]!, focus[j]!, outer[j]!, true);
    // 外側の辺と内側の辺は逆向きに囲む。逆転した三角形は折り返して他の塗りに重なる。
    if (first && cross(outer[i]!, outer[j]!, focus[i]!) * winding < 0) return;
    if (second && cross(focus[i]!, focus[j]!, outer[j]!) * winding > 0) return;
    if (first) patches.push(first);
    if (second) patches.push(second);
  }
  return { focus, patches };
}

let nextId = 0;

/** 内側・外側の対応する辺を結ぶ三角形のSVG。色と数値以外は固定のマークアップにする。 */
export function pathGradientMarkup(
  fill: Gradient,
  theme: Theme,
  width: number,
  height: number,
  d?: string,
  prefix = `path-gradient-${nextId++}`,
): string | undefined {
  return (
    markup(fill, theme, width, height, d, prefix) ??
    (fill.path?.kind === "shape"
      ? markup({ ...fill, path: { ...fill.path, kind: "circle" } }, theme, width, height, undefined, prefix)
      : undefined)
  );
}

const escapeAttr = (value: string) =>
  value.replace(/[&<>"']/gu, (ch) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[ch]!);

function markup(fill: Gradient, theme: Theme, width: number, height: number, d: string | undefined, prefix: string): string | undefined {
  const geometry = mesh(fill, width, height, d);
  if (!geometry) return;
  const safePrefix = escapeAttr(prefix);
  const stops = gradientStops(fill.stops, theme, "path");
  const colors = stops.map((s) => ({
    position: s.position / 100000,
    hex: escapeAttr(resolveColor(s.color, theme)),
    alpha: (s.color.alpha ?? 100000) / 100000,
  }));
  const stopMarkup = colors.map((s) => `<stop offset="${s.position}" stop-color="#${s.hex}" stop-opacity="${s.alpha}"/>`).join("");
  const points = (ps: Point[]) => ps.map((p) => `${p.x},${p.y}`).join(" ");
  const first = colors.findLast((stop) => stop.position === 0) ?? colors[0]!;
  const definitions = geometry.patches
    .map(
      ({ start, end }, i) =>
        `<linearGradient id="${safePrefix}-${i}" gradientUnits="userSpaceOnUse" color-interpolation="sRGB" x1="${start.x}" y1="${start.y}" x2="${end.x}" y2="${end.y}" href="#${safePrefix}-stops"/>`,
    )
    .join("");
  // Render triangles with crispEdges so semi-transparent anti-aliased seams do not bleed through; outer shape clips cleanly.
  return `<defs><linearGradient id="${safePrefix}-stops">${stopMarkup}</linearGradient>${definitions}</defs><g shape-rendering="crispEdges"><polygon points="${points(geometry.focus)}" fill="#${first.hex}" fill-opacity="${first.alpha}"/>${geometry.patches.map((p, i) => `<polygon points="${points(p.points)}" fill="url(#${safePrefix}-${i})"/>`).join("")}</g>`;
}

/** 背景と表セルのshapeは矩形。SVG図形と同じ三角形・分岐点から描く。 */
export function pathGradientTileSvg(fill: Gradient, theme: Theme, width: number, height: number): string | undefined {
  const content = pathGradientMarkup(fill, theme, width, height, undefined, "path-gradient");
  if (content === undefined) return;
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}">${content}</svg>`;
}
