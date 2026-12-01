import type { CustomGeometry } from "@ptica/core/engine";
import { PptxImportError } from "./import/diagnostics.ts";
import { a, nodes } from "./import/helpers.ts";
import { NS as IMPORT_NS, type XmlNode } from "./import/xml.ts";
import { attrs, escapeAttr } from "./xml.ts";

export function readCustomGeometry(node: XmlNode, part: string): CustomGeometry {
  const list = (parent: XmlNode | undefined, name: string) =>
    nodes(a(parent, name)).filter((child) => child.namespace === IMPORT_NS.drawing);
  const guides = (name: string): CustomGeometry["guides"] =>
    list(node, name).map((guide) => [guide.attributes.name!, guide.attributes.fmla!]);
  const rect = a(node, "rect")?.attributes;
  const position = (parent: XmlNode) => {
    const pos = a(parent, "pos");
    if (!pos) throw new PptxImportError("invalid-value", "The freeform has no position.", part);
    return pos.attributes;
  };
  return {
    adjustments: guides("avLst"),
    guides: guides("gdLst"),
    rect: [rect?.l ?? "l", rect?.t ?? "t", rect?.r ?? "r", rect?.b ?? "b"],
    handles: list(node, "ahLst").map((handle) => {
      const polar = handle.name === "ahPolar",
        pos = position(handle);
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
      return { kind: polar ? "polar" : "xy", position: [pos.x!, pos.y!], controls };
    }),
    connections: list(node, "cxnLst").map((connection) => {
      const pos = position(connection);
      return [pos.x!, pos.y!, connection.attributes.ang ?? "0"];
    }),
    paths: list(node, "pathLst").map((path) => ({
      ...path.attributes,
      commands: nodes(path)
        .filter((command) => command.namespace === IMPORT_NS.drawing)
        .map((command) => {
          const args =
            command.name === "arcTo"
              ? ["wR", "hR", "stAng", "swAng"].map((key) => command.attributes[key]!)
              : nodes(command).flatMap((point) => [point.attributes.x!, point.attributes.y!]);
          return [command.name, ...args] as CustomGeometry["paths"][number]["commands"][number];
        }),
    })),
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
