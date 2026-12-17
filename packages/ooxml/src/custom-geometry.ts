import type { CustomGeometry } from "@ptica/core/engine";
import { a, nodes } from "./import/helpers.ts";
import { NS as IMPORT_NS, type XmlNode } from "./import/xml.ts";
import { attrs, escapeAttr } from "./xml.ts";

const PATH_ATTRIBUTES = ["w", "h", "fill", "stroke", "extrusionOk"] as const;
const PATH_FILLS = new Set(["none", "norm", "lighten", "lightenLess", "darken", "darkenLess"]);
const COMMAND_ARITIES = new Map<string, number>([
  ["moveTo", 2],
  ["lnTo", 2],
  ["cubicBezTo", 6],
  ["quadBezTo", 4],
  ["arcTo", 4],
  ["close", 0],
]);

/** Parse DrawingML `<a:custGeom>` safely, returning undefined on malformed or empty geometry so callers can fall back gracefully. */
export function readCustomGeometry(node: XmlNode, _part: string): CustomGeometry | undefined {
  const list = (parent: XmlNode | undefined, name: string) =>
    nodes(a(parent, name)).filter((child) => child.namespace === IMPORT_NS.drawing);
  const readGuides = (name: string): CustomGeometry["guides"] | undefined => {
    const out: CustomGeometry["guides"] = [];
    for (const guide of list(node, name)) {
      const guideName = guide.attributes.name;
      const fmla = guide.attributes.fmla;
      if (!guideName || !fmla) return undefined;
      out.push([guideName, fmla]);
    }
    return out;
  };
  const adjustments = readGuides("avLst");
  const guides = readGuides("gdLst");
  if (!adjustments || !guides) return undefined;
  const rect = a(node, "rect")?.attributes;
  const readPos = (parent: XmlNode): [string, string] | undefined => {
    const pos = a(parent, "pos");
    if (!pos || pos.attributes.x === undefined || pos.attributes.y === undefined) return undefined;
    return [pos.attributes.x, pos.attributes.y];
  };
  const handles: CustomGeometry["handles"] = [];
  for (const handle of list(node, "ahLst")) {
    if (handle.name !== "ahXY" && handle.name !== "ahPolar") return undefined;
    const polar = handle.name === "ahPolar";
    const pos = readPos(handle);
    if (!pos) return undefined;
    const controls: CustomGeometry["handles"][number]["controls"] = [];
    for (const [axis, suffix] of (polar
      ? [
          ["radius", "R"],
          ["angle", "Ang"],
        ]
      : [
          ["x", "X"],
          ["y", "Y"],
        ]) as ["x" | "y" | "radius" | "angle", string][]) {
      const name = handle.attributes[`gdRef${suffix}`];
      if (name)
        controls.push({
          axis,
          name,
          min: handle.attributes[`min${suffix}`] ?? "-2147483647",
          max: handle.attributes[`max${suffix}`] ?? "2147483647",
        });
    }
    handles.push({ kind: polar ? "polar" : "xy", position: pos, controls });
  }
  const connections: CustomGeometry["connections"] = [];
  for (const connection of list(node, "cxnLst")) {
    const pos = readPos(connection);
    if (!pos) return undefined;
    connections.push([pos[0], pos[1], connection.attributes.ang ?? "0"]);
  }
  const paths: CustomGeometry["paths"] = [];
  for (const path of list(node, "pathLst")) {
    const commands: CustomGeometry["paths"][number]["commands"] = [];
    for (const command of nodes(path).filter((c) => c.namespace === IMPORT_NS.drawing)) {
      const arity = COMMAND_ARITIES.get(command.name);
      if (arity === undefined) return undefined;
      let args: string[];
      if (command.name === "close") {
        args = [];
      } else if (command.name === "arcTo") {
        args = [];
        for (const key of ["wR", "hR", "stAng", "swAng"]) {
          const val = command.attributes[key];
          if (val === undefined) return undefined;
          args.push(val);
        }
      } else {
        args = [];
        for (const point of nodes(command).filter((pt) => pt.namespace === IMPORT_NS.drawing && pt.name === "pt")) {
          if (point.attributes.x === undefined || point.attributes.y === undefined) return undefined;
          args.push(point.attributes.x, point.attributes.y);
        }
      }
      if (args.length !== arity) return undefined;
      commands.push([command.name, ...args] as CustomGeometry["paths"][number]["commands"][number]);
    }
    if (!commands.length) return undefined;
    const pathAttrs: Record<string, string> = {};
    for (const key of PATH_ATTRIBUTES) {
      const val = path.attributes[key];
      if (val === undefined) continue;
      if (key === "fill" && !PATH_FILLS.has(val)) continue;
      pathAttrs[key] = val;
    }
    paths.push({ ...pathAttrs, commands });
  }
  if (!paths.length) return undefined;
  return {
    adjustments,
    guides,
    rect: [rect?.l ?? "l", rect?.t ?? "t", rect?.r ?? "r", rect?.b ?? "b"],
    handles,
    connections,
    paths,
  };
}

export function customGeometryXml(geometry: CustomGeometry, overrides: Readonly<Record<string, number>>): string {
  const guides = (list: CustomGeometry["guides"], adjusted = false) =>
    list
      .map(
        ([name, formula]) =>
          `<a:gd name="${escapeAttr(name)}" fmla="${escapeAttr(adjusted && Object.hasOwn(overrides, name) ? `val ${overrides[name]}` : formula)}"/>`,
      )
      .join("");
  const handles = geometry.handles
    .map((handle) => {
      const attributes: Record<string, string> = {};
      for (const c of handle.controls) {
        const suffix = { x: "X", y: "Y", radius: "R", angle: "Ang" }[c.axis];
        attributes[`gdRef${suffix}`] = c.name;
        attributes[`min${suffix}`] = c.min;
        attributes[`max${suffix}`] = c.max;
      }
      const tag = handle.kind === "xy" ? "ahXY" : "ahPolar";
      return `<a:${tag}${attrs(attributes)}><a:pos x="${escapeAttr(handle.position[0])}" y="${escapeAttr(handle.position[1])}"/></a:${tag}>`;
    })
    .join("");
  const connections = geometry.connections
    .map(([x, y, angle]) => `<a:cxn ang="${escapeAttr(angle)}"><a:pos x="${escapeAttr(x)}" y="${escapeAttr(y)}"/></a:cxn>`)
    .join("");
  const paths = geometry.paths
    .map(
      ({ commands, ...attributes }) =>
        `<a:path${attrs(attributes)}>${commands
          .map(([command, ...values]) => {
            if (command === "close") return "<a:close/>";
            if (command === "arcTo")
              return `<a:arcTo${attrs(Object.fromEntries(["wR", "hR", "stAng", "swAng"].map((name, i) => [name, values[i]])))}/>`;
            const points: string[] = [];
            for (let i = 0; i < values.length; i += 2)
              points.push(`<a:pt x="${escapeAttr(values[i]!)}" y="${escapeAttr(values[i + 1]!)}"/>`);
            return `<a:${command}>${points.join("")}</a:${command}>`;
          })
          .join("")}</a:path>`,
    )
    .join("");
  const [l, t, r, b] = geometry.rect;
  return `<a:custGeom><a:avLst>${guides(geometry.adjustments, true)}</a:avLst><a:gdLst>${guides(geometry.guides)}</a:gdLst><a:ahLst>${handles}</a:ahLst><a:cxnLst>${connections}</a:cxnLst><a:rect${attrs({ l, t, r, b })}/><a:pathLst>${paths}</a:pathLst></a:custGeom>`;
}
