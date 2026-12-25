import {
  connectionDefinition,
  geometryGuideValues,
  geometryOutline,
  type PresetOutline,
  presetDefinition,
  presetOutline,
  routePath,
} from "@ptica/drawingml/geometry";
import type { Connection, PresetGeometry, ShapeElement } from "./drawing-view.ts";

export { isLineGeometry, PRESET_NAMES, presetOutline } from "@ptica/drawingml/geometry";

/** 旧形式の折れ線も標準プリセットに解決し、描画・調整・出力で同じ形状を使う。 */
export function shapeGeometry(shape: Pick<ShapeElement, "geometry"> & { routing?: ShapeElement["routing"] }): PresetGeometry {
  return shape.geometry === "line" && (shape.routing === "elbow" || shape.routing === "auto") ? "bentConnector3" : shape.geometry;
}
/** Whether a connector leaves and arrives along the axes of its frame, as elbows and curves do, but no straight line. */
export function isRoutedConnector(shape: Parameters<typeof shapeGeometry>[0]): boolean {
  return /^(bent|curved)Connector/.test(shapeGeometry(shape));
}
/** Whether a connector is a curve. Its route has the corners of an elbow, and the curve rounds them. */
export const isCurvedConnector = ({ geometry }: Pick<ShapeElement, "geometry">): boolean => geometry.startsWith("curvedConnector");

export function shapeOutline(shape: ShapeElement, width = shape.frame.cx, height = shape.frame.cy): PresetOutline {
  const { connectorPath: route } = shape;
  if (route) {
    const corners = route.points.map(({ x, y }) => ({ x: (x * width) / route.width, y: (y * height) / route.height }));
    return {
      paths: [{ d: routePath(corners, isCurvedConnector(shape)), fill: "none", stroke: true }],
      textRect: { x: 0, y: 0, cx: width, cy: height },
      connections: [],
    };
  }
  return shape.customGeometry
    ? geometryOutline(shape.customGeometry, width, height, shape.adjustments, "custom", { width: shape.frame.cx, height: shape.frame.cy })
    : presetOutline(shapeGeometry(shape), width, height, shape.adjustments);
}

/** 図形内の文字領域。TextBody.insets はこの領域からさらに差し引く。 */
export function shapeTextRect(shape: ShapeElement): PresetOutline["textRect"] {
  if (shape.geometry === "rect" && !shape.customGeometry) return { x: 0, y: 0, cx: shape.frame.cx, cy: shape.frame.cy };
  return shapeOutline(shape).textRect;
}
/** 文書の4方向の接続を、その方向に最も近いプリセット接続点へ対応させる。 */
export function presetConnection(shape: ShapeElement, side: Connection["side"]): { index: number; x: number; y: number } {
  const { cx, cy } = shape.frame;
  const x = side === "left" ? 0 : side === "right" ? cx : cx / 2,
    y = side === "top" ? 0 : side === "bottom" ? cy : cy / 2;
  const definition = shape.customGeometry ?? connectionDefinition(shapeGeometry(shape));
  const value = geometryGuideValues(definition, shape.frame.cx, shape.frame.cy, shape.adjustments);
  const points = definition.connections.map(([x, y]) => ({ x: shape.frame.cx ? value(x) : 0, y: shape.frame.cy ? value(y) : 0 }));
  let index = 0,
    distance = Infinity;
  for (const [i, p] of points.entries()) {
    const d = Math.hypot(p.x - x, p.y - y);
    if (d < distance) {
      distance = d;
      index = i;
    }
  }
  return { index, ...(points[index] ?? { x, y }) };
}

/** プリセット定義順の全調整値。省略値を解決し、ハンドルのない内部調整も含める。文書は変更しない。 */
export function shapeAdjustmentValues(
  shape: Pick<ShapeElement, "geometry" | "frame" | "adjustments" | "connectorPath" | "customGeometry"> & {
    routing?: ShapeElement["routing"];
  },
): Record<string, number> {
  if (shape.connectorPath) {
    const path = shape.connectorPath;
    return Object.fromEntries(
      path.points.slice(1, -2).map((p, i) => {
        const axis = i % 2 === 0 ? path.axis : path.axis === "x" ? "y" : "x";
        return [`bend${i}`, (p[axis] * shape.frame[axis === "x" ? "cx" : "cy"]) / path[axis === "x" ? "width" : "height"]];
      }),
    );
  }
  const geometry = shapeGeometry(shape);
  const definition = shape.customGeometry ?? presetDefinition(geometry);
  const value = geometryGuideValues(definition, shape.frame.cx, shape.frame.cy, shape.adjustments);
  return Object.fromEntries(definition.adjustments.map(([name]) => [name!, value(name)]));
}
