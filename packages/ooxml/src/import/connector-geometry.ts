import {
  type ConnectorPath,
  connectionPoint,
  connectorLocalPoints,
  connectorPathPoints,
  connectorPathProps,
  createFrame,
  type Frame,
  isConnectionTarget,
  isCurvedConnector,
  type LinePoint,
  lineEndpoints,
  normalizeAngle,
  points,
  presetConnection,
  type ShapeElement,
  type SlideElement,
  sameJson,
} from "@ptica/core/engine";
import { MAX_LENGTH_EMU } from "@ptica/drawingml";
import { CONNECTOR_NS, isElbowPreset, isRoutePreset, presetAdjustments, presetDimensions } from "../connector-preset.ts";
import type { ImportCode } from "./diagnostics.ts";
import { a, child, integerOf, nodes } from "./helpers.ts";
import { NS, type XmlNode } from "./xml.ts";

export interface ConnectorLink {
  references: XmlNode;
  marker: XmlNode | undefined;
}

export function connectorMarker(meta: XmlNode | undefined) {
  return nodes(a(meta, "extLst"))
    .map((ext) => child(ext, CONNECTOR_NS, "connector"))
    .find(Boolean);
}

/** PowerPoint側のプリセット・枠・調整値を正本とし、一致する調整値だけEMUの丸めを戻す。 */
function nativePoints(shape: ShapeElement, marker?: XmlNode) {
  const vertices = connectorLocalPoints(shape);
  const raw = marker?.attributes.exact;
  if (!raw || raw.length > 180) return vertices;
  const values = raw.split(" ").map(Number);
  if (values.length !== vertices.length - 1 || values.some((v) => !Number.isFinite(v) || Math.abs(v) > MAX_LENGTH_EMU)) return vertices;
  const [width, height, ...bends] = values as [number, number, ...number[]];
  if (width < 0 || height < 0) return vertices;
  const { cx, cy } = presetDimensions(width, height, bends);
  const frame = shape.frame;
  if (cx !== frame.cx || cy !== frame.cy) return vertices;
  const expected = presetAdjustments(frame.cx, frame.cy, bends);
  bends.forEach((offset, i) => {
    const key = `adj${i + 1}`,
      axis = i % 2 ? "y" : "x";
    if ((shape.adjustments[key] ?? 50000) === expected[key]) {
      vertices[i + 1]![axis] = offset;
      vertices[i + 2]![axis] = offset;
    }
  });
  const last = vertices.at(-1)!,
    prev = vertices.at(-2)!;
  last.x = width;
  last.y = height;
  if (vertices.length % 2 === 0) prev.y = height;
  else prev.x = width;
  return vertices;
}

function restorePreset(shape: ShapeElement, marker: XmlNode | undefined, sites: Partial<Record<"start" | "end", LinePoint>>) {
  const vertices = nativePoints(shape, marker);
  const f = shape.frame;
  // 直角回転はスライド座標へ展開する。縦始まりでも端点を同じ座標系で丸める。
  const aligned = f.rot % 5400000 === 0;
  const world = aligned
    ? connectorPathPoints({ ...shape, connectorPath: { width: Math.max(1, f.cx), height: Math.max(1, f.cy), axis: "x", points: vertices } })
    : vertices;
  const firstAxis = aligned && f.rot % 10800000 !== 0 ? "y" : "x";
  const otherAxis = firstAxis === "x" ? "y" : "x";
  // 同じ高さに並べたときにPowerPointが残す1ptの端数は、接続点とその隣の頂点を一緒に揃える。
  for (const side of ["start", "end"] as const) {
    const target = sites[side];
    if (!target) continue;
    let point = target;
    if (!aligned) {
      const angle = (f.rot * Math.PI) / 10800000,
        cos = Math.cos(angle),
        sin = Math.sin(angle);
      const dx = target.x - f.x - f.cx / 2,
        dy = target.y - f.y - f.cy / 2;
      point = {
        x: Math.round(f.cx / 2 + (dx * cos + dy * sin) * (f.flipH ? -1 : 1)),
        y: Math.round(f.cy / 2 + (dy * cos - dx * sin) * (f.flipV ? -1 : 1)),
      };
    }
    const first = side === "start",
      index = first ? 0 : world.length - 1;
    const normal = first || world.length % 2 === 0 ? otherAxis : firstAxis;
    world[index] = point;
    world[first ? 1 : index - 1]![normal] = point[normal];
  }
  const manual =
    (marker?.attributes.mode === "manual" || marker?.attributes.mode === "fixed" || marker?.attributes.mode === "preset") &&
    vertices.length >= 4;
  const path = world.map((p) => ({ x: Math.round(p.x), y: Math.round(p.y) }));
  const start = path[0]!,
    end = path.at(-1)!;
  const length = path.slice(1).reduce((sum, p, i) => sum + Math.abs(p.x - path[i]!.x) + Math.abs(p.y - path[i]!.y), 0);
  const dx = Math.abs(end.x - start.x),
    dy = Math.abs(end.y - start.y);
  const straight = !manual && !marker?.attributes.chain && (!dx || !dy) && length === dx + dy;
  const basis = straight && length ? (dx ? "x" : "y") : firstAxis;
  const routing = manual ? "elbow" : "auto";
  const route = connectorPathProps(
    { ...shape, routing, frame: aligned ? createFrame(0, 0, 0, 0) : f },
    straight ? [start, end] : path,
    basis,
  );
  // プリセットの枠外調整にはCoreの経路に展開できる寸法を超えるものもある。元のプリセットなら描画できる。
  if (
    route.frame.cx > MAX_LENGTH_EMU ||
    route.frame.cy > MAX_LENGTH_EMU ||
    Math.abs(route.frame.x) > MAX_LENGTH_EMU * 4 ||
    Math.abs(route.frame.y) > MAX_LENGTH_EMU * 4
  )
    return false;
  const curved = isCurvedConnector(shape);
  Object.assign(shape, route, { geometry: curved ? "curvedConnector3" : "line", adjustments: {} });
  // The geometry of a curve says what it is, so routing is only for one with an automatic route.
  if (!curved || !manual) shape.routing = routing;
  return true;
}

/** 同じ階層の図形がそろってから前方参照とPowerPointの接続点番号を解決する。 */
export function restoreConnectorRoutes(
  elements: SlideElement[],
  ids: ReadonlyMap<string, string>,
  links: ReadonlyMap<string, ConnectorLink>,
  warnFor: ReadonlyMap<string, (code: ImportCode, message: string) => void>,
): void {
  if (!links.size) return;
  const targets = new Map(elements.filter(isConnectionTarget).map((el) => [ids.get(el.id), el]));
  for (const el of elements) {
    const link = links.get(el.id);
    if (el.type !== "shape" || !link) continue;
    const warn = warnFor.get(el.id)!;
    const native = !el.connectorPath && isRoutePreset(el.geometry);
    const ends = lineEndpoints(el);
    const sites: Partial<Record<"start" | "end", LinePoint>> = {};
    for (const [end, name] of [
      ["start", "stCxn"],
      ["end", "endCxn"],
    ] as const) {
      const ref = a(link.references, name);
      if (!ref) continue;
      const target = ref.attributes.id && targets.get(ref.attributes.id);
      const tolerance = native ? points(1) + 2 : 1;
      const side =
        target &&
        (["top", "left", "bottom", "right"] as const).find((side, index) => {
          // 寸法0の継ぎ目では4辺が同じ座標になる。接続辺は保存した矩形のサイト番号で区別する。
          const joint = links.get(target.id)?.marker?.attributes.mode === "junction";
          const site = target.type === "shape" && !joint ? presetConnection(target, side).index : index;
          const p = connectionPoint(target, side);
          return (
            String(site) === ref.attributes.idx && Math.abs(ends[end].x - p.x) <= tolerance && Math.abs(ends[end].y - p.y) <= tolerance
          );
        });
      if (target && side) {
        el.connections ??= {};
        el.connections[end] = { elementId: target.id, side };
        sites[end] = connectionPoint(target, side);
      } else warn("unsupported-connection", "Kept the end point positions because the connector targets could not be determined.");
    }
    const mode = link.marker?.attributes.mode;
    if (
      native &&
      (mode === "fixed" || mode === "preset") &&
      (["start", "end"] as const).every(
        (end) => !sites[end] || (Math.abs(sites[end]!.x - ends[end].x) <= 1 && Math.abs(sites[end]!.y - ends[end].y) <= 1),
      )
    ) {
      // 比率で調整した固定プリセットは、接続先の移動後もその比率で伸縮する。
      if (mode === "fixed" && el.geometry === "bentConnector3") Object.assign(el, { geometry: "line", routing: "elbow" });
      continue;
    }
    if (native && !restorePreset(el, link.marker, sites)) {
      for (const end of ["start", "end"] as const) {
        const p = sites[end];
        if (p && (Math.abs(p.x - ends[end].x) > 1 || Math.abs(p.y - ends[end].y) > 1)) delete el.connections?.[end];
      }
      warn("invalid-connector-path", "Kept the standard connector adjustments because a bend position exceeds the path dimension limit.");
    }
  }
  if (!elements.some((el) => links.get(el.id)?.marker?.attributes.chain)) return;
  const usage = new Map<string, number>();
  for (const el of elements)
    if (el.type === "shape")
      for (const ref of Object.values(el.connections ?? {})) usage.set(ref.elementId, (usage.get(ref.elementId) ?? 0) + 1);
  for (let i = 0; i < elements.length; i++) {
    const marker = links.get(elements[i]!.id)?.marker?.attributes;
    if (!marker?.chain || marker.index !== "0") continue;
    const count = integerOf(marker.count);
    if (count === undefined || count < 2 || count > 32 || i + 2 * count - 1 > elements.length) continue;
    const pieces: ShapeElement[] = [];
    const joints: string[] = [];
    for (let j = 0; j < count; j++) {
      const part = elements[i + j * 2],
        tag = part && links.get(part.id)?.marker?.attributes;
      if (
        part?.type !== "shape" ||
        !part.connectorPath ||
        tag?.chain !== marker.chain ||
        tag.count !== marker.count ||
        tag.index !== String(j)
      )
        break;
      if (j > 0 && part.connections?.start?.elementId !== joints[j - 1]) break;
      if (j < count - 1) {
        const joint = elements[i + j * 2 + 1],
          jt = joint && links.get(joint.id)?.marker?.attributes;
        if (
          joint?.type !== "shape" ||
          jt?.mode !== "junction" ||
          jt.chain !== marker.chain ||
          jt.index !== String(j) ||
          joint.geometry !== "rect" ||
          joint.text ||
          joint.frame.cx ||
          joint.frame.cy ||
          joint.fill.kind !== "none" ||
          joint.line.kind !== "none" ||
          usage.get(joint.id) !== 2 ||
          part.connections?.end?.elementId !== joint.id
        )
          break;
        joints.push(joint.id);
      }
      pieces.push(part);
    }
    if (pieces.length !== count) continue;
    const joined = joinConnector(pieces, marker);
    if (joined) elements.splice(i, 2 * count - 1, joined);
  }
}

/** PowerPointで分離・個別に書式変更された部分は、編集を失わないよう別々のコネクタとして残す。 */
function joinConnector(pieces: ShapeElement[], marker: XmlNode["attributes"]): ShapeElement | undefined {
  const first = pieces[0]!,
    last = pieces.at(-1)!;
  // 元のプリセットのローカル軸を保ち、PPTX往復後の初期化でも同じ向きのL字に戻す。
  const base = isElbowPreset(marker.base) ? marker.base : "line";
  const axis = base !== "line" && (marker.axis === "x" || marker.axis === "y") ? marker.axis : first.connectorPath!.axis;
  const rotation = normalizeAngle(first.frame.rot + (axis === first.connectorPath!.axis ? 0 : 5400000));
  const origin = connectorPathPoints(first)[0]!;
  const angle = (rotation * Math.PI) / 10800000,
    cos = Math.cos(angle),
    sin = Math.sin(angle);
  const points: LinePoint[] = [];
  for (const piece of pieces) {
    if (piece !== first && piece.line.kind === "solid" && piece.line.headEnd.type !== "none") return;
    if (piece !== last && piece.line.kind === "solid" && piece.line.tailEnd.type !== "none") return;
    if (
      !sameJson(first.fill, piece.fill) ||
      !sameJson(first.shadow, piece.shadow) ||
      first.description !== piece.description ||
      first.name !== piece.name ||
      !sameJson(
        first.line,
        piece.line.kind === "solid" && first.line.kind === "solid"
          ? { ...piece.line, headEnd: first.line.headEnd, tailEnd: first.line.tailEnd }
          : piece.line,
      )
    )
      return;
    for (const [i, p] of connectorPathPoints(piece).entries()) {
      const dx = p.x - origin.x,
        dy = p.y - origin.y;
      const next = { x: Math.round(dx * cos + dy * sin), y: Math.round(dy * cos - dx * sin) };
      const prev = points.at(-1);
      if (prev && i === 0) {
        if (Math.abs(next.x - prev.x) > 2 || Math.abs(next.y - prev.y) > 2) return;
        continue;
      }
      if (prev) {
        const normal = (points.length % 2 === 1) === (axis === "x") ? "y" : "x";
        if (Math.abs(next[normal] - prev[normal]) > 2) return;
        next[normal] = prev[normal];
      }
      points.push(next);
    }
  }
  if (points.length < 4 || points.length > 64) return;
  const frame = { ...createFrame(Math.round(origin.x), Math.round(origin.y), 0, 0), rot: rotation };
  const route = connectorPathProps({ ...first, frame }, points, axis);
  if (
    route.frame.cx > MAX_LENGTH_EMU ||
    route.frame.cy > MAX_LENGTH_EMU ||
    Math.abs(route.frame.x) > 4 * MAX_LENGTH_EMU ||
    Math.abs(route.frame.y) > 4 * MAX_LENGTH_EMU
  )
    return;
  const connections = {
    ...(first.connections?.start && { start: first.connections.start }),
    ...(last.connections?.end && { end: last.connections.end }),
  };
  const joined: ShapeElement = {
    ...first,
    ...route,
    geometry: base,
    routing: marker.mode === "auto" ? "auto" : "elbow",
    line: first.line.kind === "solid" && last.line.kind === "solid" ? { ...first.line, tailEnd: last.line.tailEnd } : first.line,
    connections,
  };
  if (base !== "line") delete joined.routing;
  const ends = lineEndpoints(joined);
  for (const [end, piece] of [
    ["start", first],
    ["end", last],
  ] as const) {
    const original = lineEndpoints(piece)[end];
    if (Math.abs(ends[end].x - original.x) > 1 || Math.abs(ends[end].y - original.y) > 1) return;
  }
  return joined;
}

/** 単一の直交折れ線だけを読む。曲線・複数パス・未知の式は近似せず呼び出し側へ返す。 */
export function readConnectorPath(geometry: XmlNode | undefined, frame: Frame): { path: ConnectorPath; auto: boolean } | undefined {
  if (!geometry) return;
  const paths = nodes(a(geometry, "pathLst"));
  if (paths.length !== 1) return;
  const path = paths[0]!;
  const integer = (s: string | undefined) =>
    s !== undefined && /^-?\d+$/.test(s) && Number.isSafeInteger(Number(s)) && Math.abs(Number(s)) <= 204825600 ? Number(s) : undefined;
  const values = new Map<string, number>();
  if (nodes(a(geometry, "avLst")).length > 128 || nodes(a(geometry, "gdLst")).length > 512) return;
  for (const gd of nodes(a(geometry, "avLst"))) {
    const formula = gd.attributes.fmla?.match(/^val (-?\d+)$/),
      name = gd.attributes.name;
    const value = integer(formula?.[1]);
    if (value === undefined || !name) return;
    values.set(name, value);
  }
  // 書き出した経路は元の座標系で式を解き、枠の拡縮を二重に丸めない。
  const ownScale = !path.attributes.w && !path.attributes.h && values.has("routeWidth") && values.has("routeHeight");
  const width = path.attributes.w ? integer(path.attributes.w) : ownScale ? values.get("routeWidth") : Math.max(1, frame.cx);
  const height = path.attributes.h ? integer(path.attributes.h) : ownScale ? values.get("routeHeight") : Math.max(1, frame.cy);
  if (!width || !height || width < 0 || height < 0 || width > 51206400 || height > 51206400) return;
  values.set("w", ownScale ? width : frame.cx);
  values.set("h", ownScale ? height : frame.cy);
  const coordinate = (s: string | undefined) => integer(s) ?? (s ? values.get(s) : undefined);
  for (const gd of nodes(a(geometry, "gdLst"))) {
    const parts = gd.attributes.fmla?.split(/\s+/),
      name = gd.attributes.name;
    if (!parts || !name) return;
    const args = parts.slice(1).map(coordinate);
    if (args.some((v) => v === undefined)) return;
    let value: number | undefined;
    if (parts[0] === "val" && args.length === 1) value = args[0];
    else if (args.length === 3 && args[2] !== 0) {
      if (parts[0] === "*/") value = (args[0]! * args[1]!) / args[2]!;
      else if (parts[0] === "+/") value = (args[0]! + args[1]!) / args[2]!;
    }
    if (value === undefined || !Number.isFinite(value) || Math.abs(value) > 204825600) return;
    values.set(name, value);
  }
  const commands = nodes(path);
  const auto = ownScale && values.get("routeAuto") === 1;
  if (commands.length < (auto ? 2 : 4) || commands.length > 64) return;
  const points: ConnectorPath["points"] = [];
  for (const [i, command] of commands.entries()) {
    if (command.namespace !== NS.drawing || command.name !== (i ? "lnTo" : "moveTo")) return;
    const p = a(command, "pt"),
      x = coordinate(p?.attributes.x),
      y = coordinate(p?.attributes.y);
    if (x === undefined || y === undefined) return;
    points.push({ x: Math.round(x), y: Math.round(y) });
  }
  let axis: "x" | "y" | undefined = values.has("routeAxis")
    ? values.get("routeAxis") === 0
      ? "x"
      : values.get("routeAxis") === 1
        ? "y"
        : undefined
    : undefined;
  for (let i = 1; i < points.length; i++) {
    const a = points[i - 1]!,
      b = points[i]!;
    if (a.x !== b.x && a.y !== b.y) return;
    if (a.x === b.x && a.y === b.y) continue;
    const direction = a.x !== b.x ? "x" : "y",
      first = (i - 1) % 2 === 0 ? direction : direction === "x" ? "y" : "x";
    if (axis && axis !== first) return;
    axis = first;
  }
  if (!axis) return;
  return { path: { width, height, axis, points }, auto };
}
