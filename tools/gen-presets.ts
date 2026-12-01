// Generate DrawingML preset names, shape geometry and connection sites from the Apache POI 5.4.1 definitions.
// Run `node tools/gen-presets.ts` from the repository root to update the tables in `packages/drawingml/src/`.

import { readFileSync, writeFileSync } from "node:fs";
import { SaxesParser } from "saxes";

interface Node {
  name: string;
  attrs: Record<string, string>;
  children: Node[];
}
const root: Node = { name: "root", attrs: {}, children: [] },
  stack = [root];
const parser = new SaxesParser({ xmlns: true });
parser.on("opentag", (tag) => {
  const node: Node = {
    name: tag.local,
    attrs: Object.fromEntries(
      Object.values(tag.attributes)
        .filter((a) => !a.prefix)
        .map((a) => [a.local, a.value]),
    ),
    children: [],
  };
  stack.at(-1)!.children.push(node);
  stack.push(node);
});
parser.on("closetag", () => {
  stack.pop();
});
parser.write(readFileSync("tools/data/presetShapeDefinitions.xml", "utf8")).close();
const shapes = root.children[0]!.children;
const child = (n: Node, name: string) => n.children.find((c) => c.name === name);
const guides = (n: Node, name: string) => (child(n, name)?.children ?? []).map((g) => [g.attrs.name!, g.attrs.fmla!]);
const definitions = Object.fromEntries(
  shapes.map((shape) => [
    shape.name,
    {
      adjustments: guides(shape, "avLst"),
      guides: guides(shape, "gdLst"),
      handles: (child(shape, "ahLst")?.children ?? []).map((h) => ({
        kind: h.name === "ahXY" ? "xy" : "polar",
        position: [child(h, "pos")!.attrs.x!, child(h, "pos")!.attrs.y!],
        controls: [
          ["X", "x"],
          ["Y", "y"],
          ["R", "radius"],
          ["Ang", "angle"],
        ]
          .filter(([key]) => h.attrs[`gdRef${key}`])
          .map(([key, axis]) => ({ axis, name: h.attrs[`gdRef${key}`], min: h.attrs[`min${key}`], max: h.attrs[`max${key}`] })),
      })),
      rect: ["l", "t", "r", "b"].map((k) => child(shape, "rect")?.attrs[k] ?? k),
      connections: (child(shape, "cxnLst")?.children ?? []).map((c) => [child(c, "pos")!.attrs.x!, child(c, "pos")!.attrs.y!]),
      paths: child(shape, "pathLst")!.children.map((path) => ({
        ...path.attrs,
        commands: path.children.map((c) => [
          c.name,
          ...(c.name === "arcTo" ? ["wR", "hR", "stAng", "swAng"].map((k) => c.attrs[k]!) : []),
          ...c.children.flatMap((p) => [p.attrs.x!, p.attrs.y!]),
        ]),
      })),
    },
  ]),
);
const header = "// tools/gen-presets.ts で生成。出典・ライセンスは ../third-party/README.md。\n";
writeFileSync(
  "packages/drawingml/src/preset-names.ts",
  `${header}export const PRESET_NAMES = ${JSON.stringify(shapes.map((s) => s.name))} as const;\nexport type PresetGeometry = (typeof PRESET_NAMES)[number];\n`,
);
writeFileSync(
  "packages/drawingml/src/preset-data.ts",
  header +
    `import type { PresetDefinition } from "./geometry.ts";\nimport type { PresetGeometry } from "./preset-names.ts";\nexport const PRESET_DEFINITIONS: Record<PresetGeometry, PresetDefinition> = ${JSON.stringify(definitions)};\n`,
);

// 編集時の接続判定には輪郭の全パスを要しない。接続座標が参照する式を後ろからたどり、元の評価順を保つ。
const sites = Object.fromEntries(
  Object.entries(definitions).map(([name, def]) => {
    const needed = new Set(def.connections.flat());
    function dependencies(formulas: string[][]) {
      return formulas
        .toReversed()
        .filter(([key, expr]) => {
          if (!needed.delete(key!)) return false;
          for (const token of expr!.split(/\s+/).slice(1)) needed.add(token);
          return true;
        })
        .reverse();
    }
    const guides = dependencies(def.guides),
      adjustments = dependencies(def.adjustments);
    return [name, { adjustments, guides, connections: def.connections }];
  }),
);
const connectors = Object.fromEntries(
  Object.entries(definitions).filter(([name]) => /^(line|lineInv|straightConnector1|bentConnector[2-5])$/.test(name)),
);
writeFileSync(
  "packages/drawingml/src/connection-data.ts",
  header +
    `import type {PresetDefinition} from "./geometry.ts";\nimport type {PresetGeometry} from "./preset-names.ts";\n` +
    `export const CONNECTIONS: Record<PresetGeometry,Pick<PresetDefinition,"adjustments"|"guides"|"connections">> = ${JSON.stringify(sites)};\n` +
    `export const CONNECTORS: Partial<Record<PresetGeometry,PresetDefinition>> = ${JSON.stringify(connectors)};\n`,
);
