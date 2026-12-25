import type { ResizeDirection } from "@ptica/core/engine";

export type Corner = "nw" | "ne" | "sw" | "se";
export type CropEdge = "left" | "right" | "top" | "bottom";

/** What a handle drags. createHandles writes it to data-handle in the form that formatHandle gives. */
export type HandleId =
  | { readonly kind: "rotate" }
  /** The picture in the frame of an image that is cropped. */
  | { readonly kind: "pan" }
  | { readonly kind: "line"; readonly end: "start" | "end" }
  | { readonly kind: "shape" | "table"; readonly direction: ResizeDirection }
  | { readonly kind: "image" | "group"; readonly direction: Corner }
  | { readonly kind: "crop"; readonly edge: CropEdge }
  /** A row or column border of a table, an adjustment handle of a shape, or a segment of a connector, by its index. */
  | { readonly kind: "row" | "column" | "adjust" | "segment"; readonly index: number };

const DIRECTIONS: readonly string[] = ["nw", "n", "ne", "e", "se", "s", "sw", "w"] satisfies ResizeDirection[];
const CORNERS: readonly string[] = ["nw", "ne", "sw", "se"] satisfies Corner[];
const EDGES: readonly string[] = ["left", "right", "top", "bottom"] satisfies CropEdge[];

/** The handle that the data-handle of a node names, or undefined when it names none. */
export function parseHandle(text: string): HandleId | undefined {
  const [kind, value, ...rest] = text.split(":");
  if (rest.length) return undefined;
  switch (kind) {
    case "rotate":
    case "pan":
      return value === undefined ? { kind } : undefined;
    case "line":
      return value === "start" || value === "end" ? { kind, end: value } : undefined;
    case "shape":
    case "table":
      return value !== undefined && DIRECTIONS.includes(value) ? { kind, direction: value as ResizeDirection } : undefined;
    case "image":
    case "group":
      return value !== undefined && CORNERS.includes(value) ? { kind, direction: value as Corner } : undefined;
    case "crop":
      return value !== undefined && EDGES.includes(value) ? { kind, edge: value as CropEdge } : undefined;
    case "row":
    case "column":
    case "adjust":
    case "segment":
      return value !== undefined && /^\d+$/.test(value) ? { kind, index: Number(value) } : undefined;
    default:
      return undefined;
  }
}

/** The data-handle of a handle, such as "shape:nw", "line:start" or "adjust:3". */
export function formatHandle(handle: HandleId): string {
  switch (handle.kind) {
    case "rotate":
    case "pan":
      return handle.kind;
    case "line":
      return `line:${handle.end}`;
    case "crop":
      return `crop:${handle.edge}`;
    case "shape":
    case "table":
    case "image":
    case "group":
      return `${handle.kind}:${handle.direction}`;
    default:
      return `${handle.kind}:${handle.index}`;
  }
}
