// Replaces the workspace paths in the image contents of propose_edits with the assetIds of the imported images. The
// import, the placement, the deletion of an old image and a change of stacking order then form one proposal, so that the
// user never approves an intermediate state.
import type { ImageAsset } from "@ptica/extension-office/model";
import { toolError } from "./tool-error.ts";

export interface ImportedImage {
  raster: ImageAsset;
  vector?: ImageAsset;
}

type RecordValue = Record<string, unknown>;
const record = (value: unknown): value is RecordValue => value !== null && typeof value === "object" && !Array.isArray(value);

// The input and metadata of extensions are the caller's JSON. Only the fields of commands that can place images are followed.
function mapImagePaths(edits: unknown[], image: (node: RecordValue, path: string) => unknown): unknown[] {
  const content = (node: unknown) => {
    if (!record(node) || node.type !== "image" || typeof node.path !== "string") return node;
    if (node.assetId !== undefined) throw toolError("invalid-input", "For an image, supply exactly one of assetId and path.");
    return image(node, node.path);
  };
  const layout = (node: unknown): unknown => {
    if (
      record(node) &&
      typeof node.type === "string" &&
      ["rows", "columns", "grid", "absolute"].includes(node.type) &&
      Array.isArray(node.children)
    )
      return { ...node, children: node.children.map(layout) };
    return content(node);
  };
  return edits.map((edit) => {
    if (!record(edit)) return edit;
    if (edit.type === "composeSlide") return { ...edit, layout: layout(edit.layout) };
    if (edit.type === "addContent" || edit.type === "addDesignContent") return { ...edit, content: content(edit.content) };
    return edit;
  });
}

/** The image paths in a proposal, without duplicates, in order of appearance. */
export function imagePaths(edits: unknown[]): string[] {
  const found = new Set<string>();
  mapImagePaths(edits, (node, path) => {
    found.add(path);
    return node;
  });
  return [...found];
}

/** Replaces paths with assetIds and puts the registration of the imported images at the start of the proposal. */
export function withImportedImages(edits: unknown[], assets: ReadonlyMap<string, ImportedImage>, assetCount: number): unknown[] {
  const replaced = mapImagePaths(edits, ({ path: _, ...node }, path) => {
    const { raster, vector } = assets.get(path)!;
    return { ...node, assetId: raster.id, ...(vector ? { vectorAssetId: vector.id } : {}) };
  });
  const all = [...assets.values()].flatMap(({ raster, vector }) => (vector ? [vector, raster] : [raster]));
  return [...all.map((asset, i) => ({ type: "insertAsset", index: assetCount + i, asset })), ...replaced];
}

const shift = (index: number, offset: number) => (index >= offset ? index - offset : undefined);
/**
 * Maps the positions in an error (index, edits[N] in the message and the paths of diagnostics) back to the edits that the
 * AI sent, by the offset edits that the host added at the start. An error in an edit that the host added gets no number;
 * it names that edit as hostEdit.
 */
export function originalEditPositions<T extends Record<string, unknown>>(
  body: T,
  offset: number,
  hostEdit: (index: number) => string = () => "Register imported image",
): T {
  if (!offset) return body;
  const out: Record<string, unknown> = { ...body };
  if (typeof body.index === "number") {
    const index = shift(body.index, offset);
    if (index === undefined) delete out.index;
    else out.index = index;
  }
  if (typeof body.error === "string")
    out.error = body.error.replace(/edits\[(\d+)\]( ?)/gu, (_, n: string, space: string) => {
      const index = shift(Number(n), offset);
      return index === undefined ? hostEdit(Number(n)) : `edits[${index}]${space}`;
    });
  if (Array.isArray(body.diagnostics))
    out.diagnostics = body.diagnostics.map((d: unknown) => {
      if (!record(d) || !Array.isArray(d.path) || d.path[0] !== "edits" || typeof d.path[1] !== "number") return d;
      const index = shift(d.path[1], offset);
      // Positions inside edits that the AI did not send are not shown.
      return index === undefined ? { ...d, path: [] } : { ...d, path: ["edits", index, ...d.path.slice(2)] };
    });
  return out as T;
}
