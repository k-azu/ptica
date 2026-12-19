import { createFrame, createShape, OperationError } from "@ptica/core/app-api";
import type { CustomGeometry, ShapeElement } from "./schema.ts";

/** 作成中の頂点と制御点。すべてスライド上のEMU座標。 */
export interface FreeformNode {
  x: number;
  y: number;
  incoming?: { x: number; y: number };
  outgoing?: { x: number; y: number };
}

/** 利用者が指定した点から、編集可能なDrawingMLの直線・三次ベジェのパスを作る。 */
export function createFreeform(id: string, nodes: readonly FreeformNode[], closed = false): ShapeElement {
  if (nodes.length < (closed ? 3 : 2) || nodes.length > 1000)
    throw new OperationError("invalid-freeform", "Supply 2–1000 freeform points, with at least 3 for a closed path.");
  const points = nodes.flatMap((node) => [node, ...(node.incoming ? [node.incoming] : []), ...(node.outgoing ? [node.outgoing] : [])]);
  if (points.some((p) => !Number.isSafeInteger(p.x) || !Number.isSafeInteger(p.y)))
    throw new OperationError("invalid-freeform", "Specify freeform coordinates in integer EMU.");
  const left = Math.min(...points.map((p) => p.x)),
    top = Math.min(...points.map((p) => p.y));
  const width = Math.max(1, Math.max(...points.map((p) => p.x)) - left),
    height = Math.max(1, Math.max(...points.map((p) => p.y)) - top);
  const xy = (p: { x: number; y: number }): [string, string] => [String(p.x - left), String(p.y - top)];
  const commands: CustomGeometry["paths"][number]["commands"] = [["moveTo", ...xy(nodes[0]!)]];
  const segment = (a: FreeformNode, b: FreeformNode) => {
    commands.push(a.outgoing || b.incoming ? ["cubicBezTo", ...xy(a.outgoing ?? a), ...xy(b.incoming ?? b), ...xy(b)] : ["lnTo", ...xy(b)]);
  };
  for (let i = 1; i < nodes.length; i++) segment(nodes[i - 1]!, nodes[i]!);
  if (closed) {
    if (nodes.at(-1)!.outgoing || nodes[0]!.incoming) segment(nodes.at(-1)!, nodes[0]!);
    commands.push(["close"]);
  }
  return createShape(id, "rect", createFrame(left, top, width, height), {
    name: "自由曲線",
    text: null,
    fill: closed ? { kind: "solid", color: { kind: "theme", value: "accent1" } } : { kind: "none" },
    line: {
      kind: "solid",
      color: { kind: "theme", value: "accent1" },
      width: 12700,
      dash: "solid",
      headEnd: { type: "none", width: "med", length: "med" },
      tailEnd: { type: "none", width: "med", length: "med" },
    },
    customGeometry: {
      adjustments: [],
      guides: [],
      handles: [],
      connections: [],
      rect: ["l", "t", "r", "b"],
      paths: [{ w: String(width), h: String(height), commands }],
    },
  });
}
