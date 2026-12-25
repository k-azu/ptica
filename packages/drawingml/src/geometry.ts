import { CONNECTIONS, CONNECTORS } from "./connection-data.ts";
import { OperationError } from "./errors.ts";
import { PRESET_DEFINITIONS } from "./preset-data.ts";
import { FULL, geometryGuideValues, RAD } from "./preset-guides.ts";
import type { PresetGeometry } from "./preset-names.ts";

export { geometryGuideValues, presetGuideValues } from "./preset-guides.ts";
export { PRESET_NAMES, type PresetGeometry } from "./preset-names.ts";

export function connectionDefinition(name: PresetGeometry) {
  return CONNECTIONS[name];
}
/** The corners of the route of a connector. A curve has those of the elbow with the same adjustments, and rounds them. */
export function connectorPoints(name: PresetGeometry, width: number, height: number, adjustments: Readonly<Record<string, number>>) {
  const def = CONNECTORS[name.replace("curved", "bent") as PresetGeometry];
  if (!def) return [];
  const value = geometryGuideValues(def, width, height, adjustments, name);
  return def.paths.flatMap((p) =>
    p.commands.filter((c) => c[0] === "moveTo" || c[0] === "lnTo").map((c) => ({ x: value(c[1]), y: value(c[2]) })),
  );
}
export function presetDefinition(name: PresetGeometry): PresetDefinition {
  return PRESET_DEFINITIONS[name];
}
export interface PresetDefinition {
  adjustments: string[][];
  guides: string[][];
  handles: {
    kind: "xy" | "polar";
    position: string[];
    controls: { axis: "x" | "y" | "radius" | "angle"; name: string; min: string; max: string }[];
  }[];
  rect: string[];
  connections: string[][];
  paths: { w?: string; h?: string; fill?: string; stroke?: string; extrusionOk?: string; commands: string[][] }[];
}
export interface PresetPath {
  d: string;
  fill: "norm" | "none" | "lighten" | "lightenLess" | "darken" | "darkenLess";
  stroke: boolean;
}
export interface PresetOutline {
  paths: PresetPath[];
  textRect: { x: number; y: number; cx: number; cy: number };
  connections: { x: number; y: number }[];
}
export function isPresetGeometry(name: string): name is PresetGeometry {
  return Object.hasOwn(PRESET_DEFINITIONS, name);
}
/** 線のプリセットは塗りや文字を持たない状態で挿入する。 */
export function isLineGeometry(name: PresetGeometry): boolean {
  return name === "line" || name === "lineInv" || name === "straightConnector1" || /^(bent|curved)Connector[2-5]$/.test(name);
}
const num = (v: number) => {
  if (!Number.isFinite(v)) throw new OperationError("invalid-geometry", "Nonfinite shape coordinates.");
  return String(Math.round(v * 1e6) / 1e6);
};

/**
 * The SVG path of a route through its corners. A curve passes the middle of each inner segment along that segment, as
 * the curved presets do.
 */
export function routePath(corners: readonly { x: number; y: number }[], curved: boolean): string {
  type Point = (typeof corners)[number];
  const at = (...points: Point[]) => points.map(({ x, y }) => `${num(x)} ${num(y)}`).join(" ");
  const middle = (a: Point, b: Point) => ({ x: (a.x + b.x) / 2, y: (a.y + b.y) / 2 });
  const [start, ...others] = corners;
  const last = others.length - 1;
  if (!curved || last < 1) return [`M ${at(start!)}`, ...others.map((point) => `L ${at(point)}`)].join(" ");
  let from = start!;
  const parts = [`M ${at(from)}`];
  for (const [index, corner] of others.slice(0, last).entries()) {
    const to = index === last - 1 ? others[last]! : middle(corner, others[index + 1]!);
    parts.push(`C ${at(middle(from, corner), middle(corner, to), to)}`);
    from = to;
  }
  return parts.join(" ");
}

/** DrawingML のガイド式とパスを評価する。寸法は呼出側の座標単位のまま返す。 */
export function presetOutline(
  name: PresetGeometry,
  width: number,
  height: number,
  adjustments: Readonly<Record<string, number>> = {},
): PresetOutline {
  const def = PRESET_DEFINITIONS[name];
  return geometryOutline(def, width, height, adjustments, name);
}

export function geometryOutline(
  def: PresetDefinition,
  width: number,
  height: number,
  adjustments: Readonly<Record<string, number>> = {},
  name = "custom",
  coordinateSize = { width, height },
): PresetOutline {
  const w = Math.max(0, width),
    h = Math.max(0, height);
  const cw = Math.max(0, coordinateSize.width),
    ch = Math.max(0, coordinateSize.height),
    scaleX = cw ? w / cw : 0,
    scaleY = ch ? h / ch : 0;
  const value = geometryGuideValues(def, cw, ch, adjustments, name);
  const paths = def.paths.map((path): PresetPath => {
    const sx = path.w ? w / Number(path.w) : scaleX,
      sy = path.h ? h / Number(path.h) : scaleY;
    let x = 0,
      y = 0,
      startX = 0,
      startY = 0;
    const d: string[] = [];
    const point = (a: number, b: number) => `${num(a * sx)} ${num(b * sy)}`;
    for (const [cmd, ...args] of path.commands) {
      const v = args.map(value);
      switch (cmd) {
        case "moveTo":
          x = startX = v[0]!;
          y = startY = v[1]!;
          d.push(`M ${point(x, y)}`);
          break;
        case "lnTo":
          x = v[0]!;
          y = v[1]!;
          d.push(`L ${point(x, y)}`);
          break;
        case "quadBezTo":
          x = v[2]!;
          y = v[3]!;
          d.push(`Q ${point(v[0]!, v[1]!)} ${point(x, y)}`);
          break;
        case "cubicBezTo":
          x = v[4]!;
          y = v[5]!;
          d.push(`C ${point(v[0]!, v[1]!)} ${point(v[2]!, v[3]!)} ${point(x, y)}`);
          break;
        case "close":
          d.push("Z");
          x = startX;
          y = startY;
          break;
        case "arcTo": {
          const [rx0 = 0, ry0 = 0, angle = 0, sweep0 = 0] = v;
          const rx = Math.abs(rx0),
            ry = Math.abs(ry0),
            sweep = Math.max(-FULL, Math.min(FULL, sweep0));
          // OOXML は楕円の中心からの角度、SVG は楕円上の終点を指定する。
          const polar = (a: number) => {
            const c = Math.cos(a * RAD),
              s = Math.sin(a * RAD),
              den = Math.hypot(ry * c, rx * s);
            return den ? ([(rx * ry * c) / den, (rx * ry * s) / den] as const) : ([0, 0] as const);
          };
          const start = polar(angle),
            cx = x - start[0],
            cy = y - start[1];
          const count = Math.max(1, Math.ceil(Math.abs(sweep) / (FULL / 2)));
          for (let i = 1; i <= count; i++) {
            const end = polar(angle + (sweep * i) / count);
            x = cx + end[0];
            y = cy + end[1];
            if (rx === 0 || ry === 0) d.push(`L ${point(x, y)}`);
            else d.push(`A ${num(rx * sx)} ${num(ry * sy)} 0 0 ${sweep >= 0 ? 1 : 0} ${point(x, y)}`);
          }
          break;
        }
        default:
          throw new OperationError("invalid-geometry", `Unsupported shape path command: ${cmd}`);
      }
    }
    return { d: d.join(" "), fill: (path.fill ?? "norm") as PresetPath["fill"], stroke: path.stroke !== "false" && path.stroke !== "0" };
  });
  // DrawingML は全パスの塗りを描いた後に線を描く。同じ塗りの領域は透明度を重ねない。
  const painted: PresetPath[] = [];
  for (const path of paths) {
    if (path.fill === "none") continue;
    const last = painted.at(-1);
    if (last?.fill === path.fill) last.d += ` ${path.d}`;
    else painted.push({ ...path, stroke: false });
  }
  painted.push(...paths.filter((path) => path.stroke).map((path) => ({ ...path, fill: "none" as const })));
  const [l = 0, t = 0, r = cw, b = ch] = def.rect.map(value);
  return {
    paths: painted,
    textRect: { x: l * scaleX, y: t * scaleY, cx: Math.max(0, r - l) * scaleX, cy: Math.max(0, b - t) * scaleY },
    connections: def.connections.map(([x, y]) => ({ x: value(x) * scaleX, y: value(y) * scaleY })),
  };
}
