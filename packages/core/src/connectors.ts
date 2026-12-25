import { locateElement, OperationError } from "./apply.ts";
import { autoConnectorRoute, outwardSide } from "./connector-auto.ts";
import { connectorEndpointProps } from "./connector-edit.ts";
import { connectionPoint, lineEndpoints, MAX_CURVE_CORNERS } from "./connector-path.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Connection, Connections, Deck, Frame, ShapeElement, SlideElement } from "./drawing-view.ts";
import { isConnectionTarget } from "./element-traits.ts";
import { createShape } from "./factory.ts";
import { parentVectorToFrame, type Rect, visualBounds } from "./geometry.ts";
import { isCurvedConnector, isLineGeometry, isRoutedConnector, shapeGeometry } from "./preset-geometry.ts";
import { sameJson } from "./snapshot.ts";
import { surfaces } from "./surface.ts";

export interface LinePoint {
  x: number;
  y: number;
}
export { connectionPoint, lineEndpoints } from "./connector-path.ts";

function frameBetween(start: LinePoint, end: LinePoint, inverse = false, rotation = 0): Frame {
  // The rotation holds the directions in which an elbow or a curve leaves and arrives, also after its ends move.
  if (rotation) {
    const local = parentVectorToFrame({ rot: rotation, flipH: false, flipV: false }, { x: end.x - start.x, y: end.y - start.y });
    const x = Math.round(local.x),
      y = Math.round(local.y);
    // 直角では半EMUだけ左上へ寄せると、端点の整数丸めで元の座標に戻る。
    const round = rotation % 5400000 === 0 ? Math.floor : Math.round;
    return {
      x: round((start.x + end.x - Math.abs(x)) / 2),
      y: round((start.y + end.y - Math.abs(y)) / 2),
      cx: Math.abs(x),
      cy: Math.abs(y),
      rot: rotation,
      flipH: x < 0,
      flipV: y < 0 !== inverse,
    };
  }
  return {
    x: Math.min(start.x, end.x),
    y: Math.min(start.y, end.y),
    cx: Math.abs(end.x - start.x),
    cy: Math.abs(end.y - start.y),
    rot: 0,
    flipH: start.x > end.x,
    flipV: start.y > end.y !== inverse,
  };
}
export type ConnectorKind = "straight" | "elbow" | "curved";
/** What a person sees a line as, whatever preset or routing it has. */
export function connectorKind(shape: ShapeElement): ConnectorKind {
  if (isCurvedConnector(shape)) return "curved";
  return isRoutedConnector(shape) ? "elbow" : "straight";
}

type LineProps = Extract<Operation, { type: "setElementProps" }>["props"];
/** The properties of an elbow or a curve whose route the editor chooses, now and whenever the shapes at its ends move. */
function automaticRoute(shape: ShapeElement, curved: boolean, deck?: Deck): LineProps {
  const { start, end } = lineEndpoints(shape);
  const common = { geometry: curved ? "curvedConnector3" : "line", routing: "auto", adjustments: {} } as const;
  // The editor finds the shapes at the ends, and the route around them, when it applies the change.
  if (!deck && shape.connections) return { ...common, frame: frameBetween(start, end), connectorPath: null };
  const port = (ref?: Connection) => {
    const element = ref && deck && locateElement(deck, ref.elementId)?.element;
    return element && { element, side: ref.side };
  };
  return { ...common, ...autoConnectorRoute(start, end, port(shape.connections?.start), port(shape.connections?.end), curved) };
}
/** Lets the editor choose the route of an elbow or a curve, in place of the bends that a person moved. */
export function resetConnectorRoute(shape: ShapeElement, deck?: Deck): Operation[] {
  if (!isRoutedConnector(shape)) return [];
  const props = automaticRoute(shape, isCurvedConnector(shape), deck);
  if (Object.entries(props).every(([key, value]) => sameJson(shape[key as keyof ShapeElement], value))) return [];
  return [{ type: "setElementProps", elementId: shape.id, props }];
}
/**
 * Makes a line straight, an elbow or a curve between the same ends. An elbow and a curve take over each other's bends,
 * except that a curve has no route for an elbow with more segments than a preset. That one gets an automatic route.
 */
export function setConnectorKind(deck: Deck, shape: ShapeElement, kind: ConnectorKind): Operation[] {
  const from = connectorKind(shape);
  if (kind === from) return [];
  const change = (props: LineProps): Operation[] => [{ type: "setElementProps", elementId: shape.id, props }];
  if (kind === "straight") {
    const { start, end } = lineEndpoints(shape);
    return change({ geometry: "line", routing: null, connectorPath: null, adjustments: {}, frame: frameBetween(start, end) });
  }
  const curved = kind === "curved";
  const { connectorPath: path, frame, adjustments } = shape;
  if (from === "straight" || shape.routing === "auto" || (curved && path && path.points.length > MAX_CURVE_CORNERS))
    return change(automaticRoute(shape, curved, deck));
  const bends = { frame, adjustments, ...(path && { connectorPath: path }) };
  const preset = path ? "bentConnector3" : shapeGeometry(shape).replace("curved", "bent");
  if (curved) return change({ ...bends, geometry: preset.replace("bent", "curved") as ShapeElement["geometry"], routing: null });
  return change(
    preset === "bentConnector3"
      ? { ...bends, geometry: "line", routing: "elbow" }
      : { ...bends, geometry: preset as ShapeElement["geometry"], routing: null },
  );
}

function elbowRotation(from: Connection["side"], to: Connection["side"], start: LinePoint, end: LinePoint): number {
  const vertical = (side: Connection["side"]) => side === "top" || side === "bottom";
  return vertical(from) && vertical(to) && start.x !== end.x ? 5400000 : 0;
}

/**
 * 2つの要素の位置関係から、向かい合う辺を選ぶ。上下に離れていれば（縦の範囲が重ならなければ）上下、
 * 左右に離れていれば左右、斜めに離れていれば隙間の大きい方向。重なるときは中心の向きで決める。
 */
function facingSides(start: SlideElement, end: SlideElement): { start: Connection["side"]; end: Connection["side"] } {
  return facingBounds(start.frame, end.frame);
}

function facingBounds(a: Rect, b: Rect): { start: Connection["side"]; end: Connection["side"] } {
  const vGap = Math.max(b.y - (a.y + a.cy), a.y - (b.y + b.cy)),
    hGap = Math.max(b.x - (a.x + a.cx), a.x - (b.x + b.cx));
  const below = b.y + b.cy / 2 >= a.y + a.cy / 2,
    right = b.x + b.cx / 2 >= a.x + a.cx / 2;
  const vertical = vGap > 0 ? hGap <= 0 || vGap >= hGap : hGap <= 0 && Math.abs(b.y - a.y) > Math.abs(b.x - a.x);
  if (vertical) return below ? { start: "bottom", end: "top" } : { start: "top", end: "bottom" };
  return right ? { start: "right", end: "left" } : { start: "left", end: "right" };
}

export interface ConnectorOptions {
  /** 接続する辺。"auto"は位置関係から向かい合う辺を選ぶ。自動経路ではこれが既定。他の経路では右辺から左辺。 */
  startSide?: Connection["side"] | "auto";
  endSide?: Connection["side"] | "auto";
  /** 線の書式。省略した項目は既定（dk1・1pt・実線・終点に三角）。 */
  line?: Partial<Extract<ShapeElement["line"], { kind: "solid" }>>;
}

export function addConnector(
  deck: Deck,
  id: string,
  startId: string,
  endId: string,
  routing: NonNullable<ShapeElement["routing"]> = "straight",
  options: ConnectorOptions = {},
): Operation[] {
  const start = locateElement(deck, startId),
    end = locateElement(deck, endId);
  if (
    !start ||
    !end ||
    start.surface !== end.surface ||
    start.parentId !== end.parentId ||
    startId === endId ||
    !isConnectionTarget(start.element) ||
    !isConnectionTarget(end.element)
  )
    throw new OperationError("invalid-target", "Select two shapes on the same slide and in the same group.");
  const facing =
    routing === "auto" ? facingBounds(visualBounds(start.element), visualBounds(end.element)) : facingSides(start.element, end.element);
  const sideOf = (el: SlideElement, side: ConnectorOptions["startSide"], world: Connection["side"], fallback: Connection["side"]) => {
    if (routing === "auto" && (!side || side === "auto"))
      return (["top", "right", "bottom", "left"] as const).find((s) => outwardSide(el.frame, s) === world)!;
    return side === "auto" ? world : (side ?? fallback);
  };
  const startSide = sideOf(start.element, options.startSide, facing.start, "right"),
    endSide = sideOf(end.element, options.endSide, facing.end, "left");
  const a = connectionPoint(start.element, startSide),
    b = connectionPoint(end.element, endSide);
  // カギ線の既定は横・縦・横。上下の辺どうしは90°回したカギ線にして縦・横・縦で結ぶ（PowerPointと同じ表し方）。
  const rotation = routing === "elbow" ? elbowRotation(startSide, endSide, a, b) : 0;
  const element = createShape(id, "line", frameBetween(a, b, false, rotation), {
    fill: { kind: "none" },
    routing,
    ...(routing === "auto"
      ? autoConnectorRoute(a, b, { element: start.element, side: startSide }, { element: end.element, side: endSide })
      : {}),
    connections: { start: { elementId: startId, side: startSide }, end: { elementId: endId, side: endSide } },
    line: {
      kind: "solid",
      color: { kind: "theme", value: "dk1" },
      width: 12700,
      dash: "solid",
      headEnd: { type: "none", width: "med", length: "med" },
      tailEnd: { type: "triangle", width: "med", length: "med" },
      ...options.line,
    },
  });
  return [
    {
      type: "insertElement",
      slideId: start.surface.id,
      parentId: start.parentId,
      index: Number.MAX_SAFE_INTEGER,
      element,
    },
  ];
}
/**
 * Where a line can connect to an element beside it: the four standard points of a shape, an image or a custom element as it
 * is turned, flipped and adjusted. Any other element has none.
 */
export function connectionSites(element: SlideElement): (Connection & LinePoint)[] {
  if (!isConnectionTarget(element)) return [];
  return (["top", "left", "bottom", "right"] as const).map((side) => ({
    elementId: element.id,
    side,
    ...connectionPoint(element, side),
  }));
}
/** The connection sites of the elements beside a line. */
export function lineConnectionSites(deck: Deck, id: string): (Connection & LinePoint)[] {
  const loc = locateElement(deck, id);
  if (!loc) throw new OperationError("not-found", "Line not found.");
  const siblings = loc.parentId
    ? (locateElement(deck, loc.parentId)!.element as Extract<SlideElement, { type: "group" }>).children
    : loc.surface.elements;
  return siblings.filter((el) => el.id !== id).flatMap(connectionSites);
}
/** 端点を移動し、近い図形の接続点へ接続する。0は完全一致のみ、nullは接続しない。 */
export function moveLineEnd(deck: Deck, id: string, end: "start" | "end", point: LinePoint, tolerance: number | null = 0): Operation[] {
  if (![point.x, point.y].every(Number.isFinite) || (tolerance !== null && (!Number.isFinite(tolerance) || tolerance < 0)))
    throw new OperationError("invalid-point", "Invalid endpoint coordinates.");
  const loc = locateElement(deck, id);
  if (loc?.element.type !== "shape" || !isLineGeometry(loc.element.geometry) || loc.element.text)
    throw new OperationError("invalid-target", "Select a line or connector without text.");
  const line = loc.element,
    ends = lineEndpoints(line),
    connections: Connections = { ...line.connections };
  delete connections[end];
  let nearest = tolerance ?? -1,
    selected: Connection | undefined,
    position = { x: Math.round(point.x), y: Math.round(point.y) };
  if (tolerance !== null)
    for (const p of lineConnectionSites(deck, id)) {
      const distance = Math.hypot(point.x - p.x, point.y - p.y);
      if (distance <= nearest) {
        nearest = distance;
        selected = { elementId: p.elementId, side: p.side };
        position = { x: p.x, y: p.y };
      }
    }
  if (selected) connections[end] = selected;
  ends[end] = position;
  const port = (ref?: Connection) => ref && { element: locateElement(deck, ref.elementId)!.element, side: ref.side };
  return [
    {
      type: "setElementProps",
      elementId: id,
      props: {
        ...(line.routing === "auto"
          ? autoConnectorRoute(ends.start, ends.end, port(connections.start), port(connections.end), isCurvedConnector(line))
          : line.connectorPath
            ? connectorEndpointProps(line, ends)
            : {
                frame: frameBetween(ends.start, ends.end, line.geometry === "lineInv", isRoutedConnector(line) ? line.frame.rot : 0),
              }),
        connections: Object.keys(connections).length ? connections : null,
      },
    },
  ];
}
/** 解決済みの線の枠を接続先へ追従させる。移動・削除と同じUndoに含める。 */
export function connectionOperations(before: Deck, deck: Deck, surfaceIds: readonly string[]): Operation[] {
  const result: Operation[] = [];
  const visit = (elements: SlideElement[]) => {
    const siblings = new Map(elements.map((el) => [el.id, el]));
    for (const el of elements) {
      if (el.type === "group") {
        visit(el.children);
        continue;
      }
      if (el.type !== "shape" || (!el.connections && el.routing !== "auto")) continue;
      // 書式・本文だけの変更ではPowerPointで調整された折れ位置を保持する。
      if (el.routing === "auto" && el.connectorPath) {
        const previous = locateElement(before, el.id)?.element;
        if (
          previous?.type === "shape" &&
          previous.routing === "auto" &&
          sameJson(previous.frame, el.frame) &&
          sameJson(previous.connections, el.connections) &&
          Object.values(el.connections ?? {}).every((ref) => {
            const old = locateElement(before, ref.elementId)?.element,
              target = siblings.get(ref.elementId);
            return (
              old &&
              target &&
              isConnectionTarget(target) &&
              (old === target ||
                (sameJson(old.frame, target.frame) && sameJson(connectionPoint(old, ref.side), connectionPoint(target, ref.side))))
            );
          })
        )
          continue;
      }
      if (!isLineGeometry(el.geometry) || el.text)
        throw new OperationError("invalid-connection", "Set a connection on a line or connector without text.");
      const originalEnds = lineEndpoints(el),
        ends = { ...originalEnds },
        connections = { ...el.connections };
      for (const side of ["start", "end"] as const) {
        const ref = connections[side];
        if (!ref) continue;
        const destination = siblings.get(ref.elementId);
        if (!destination || !isConnectionTarget(destination)) {
          if (!locateElement(before, ref.elementId)) throw new OperationError("invalid-connection", "Connection target shape not found.");
          delete connections[side];
        } else ends[side] = connectionPoint(destination, ref.side);
      }
      if (el.routing === "auto") {
        const port = (ref?: Connection) => ref && { element: siblings.get(ref.elementId)!, side: ref.side };
        const route = autoConnectorRoute(ends.start, ends.end, port(connections.start), port(connections.end), isCurvedConnector(el));
        const next = Object.keys(connections).length ? connections : undefined;
        if (!sameJson(route.frame, el.frame) || !sameJson(route.connectorPath, el.connectorPath) || !sameJson(next, el.connections))
          result.push({ type: "setElementProps", elementId: el.id, props: { ...route, connections: next ?? null } });
        continue;
      }
      // 回転した枠は端点からの逆算で丸めが生じる。接続位置が既存の検証精度内なら
      // その枠を維持し、Redoや無関係な編集で繰り返し丸め直さない。
      const resolved =
        isRoutedConnector(el) &&
        el.frame.rot !== 0 &&
        (["start", "end"] as const).every(
          (side) => Math.abs(ends[side].x - originalEnds[side].x) <= 1 && Math.abs(ends[side].y - originalEnds[side].y) <= 1,
        );
      if (el.connectorPath) {
        const sameEnds = (["start", "end"] as const).every(
          (side) => Math.abs(ends[side].x - originalEnds[side].x) <= 1 && Math.abs(ends[side].y - originalEnds[side].y) <= 1,
        );
        const next = Object.keys(connections).length ? connections : null;
        if (!sameEnds || !sameJson(connections, el.connections))
          result.push({
            type: "setElementProps",
            elementId: el.id,
            props: { ...(!sameEnds ? connectorEndpointProps(el, ends) : {}), connections: next },
          });
        continue;
      }
      const frame = resolved
          ? el.frame
          : frameBetween(ends.start, ends.end, el.geometry === "lineInv", isRoutedConnector(el) ? el.frame.rot : 0),
        next = Object.keys(connections).length ? connections : null;
      if (!sameJson(frame, el.frame) || !sameJson(connections, el.connections))
        result.push({ type: "setElementProps", elementId: el.id, props: { frame, connections: next } });
    }
  };
  for (const surface of surfaces(deck)) if (surfaceIds.includes(surface.id)) visit(surface.elements);
  return result;
}
