// Replaces the workspace paths in the image contents of edit_deck with the assetIds of the images that the host read, so
// that an agent places an image of the workspace in one call.
import type { ImageAsset } from "@ptica/core/app-api";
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

/** The image paths in the edits, without duplicates, in order of appearance. */
export function imagePaths(edits: unknown[]): string[] {
  const found = new Set<string>();
  mapImagePaths(edits, (node, path) => {
    found.add(path);
    return node;
  });
  return [...found];
}

/** The edits with each path replaced by the assetId of its image. The host registers the images. */
export function withAssetIds(edits: unknown[], images: ReadonlyMap<string, ImportedImage>): unknown[] {
  return mapImagePaths(edits, ({ path: _, ...node }, path) => {
    const { raster, vector } = images.get(path)!;
    return { ...node, assetId: raster.id, ...(vector ? { vectorAssetId: vector.id } : {}) };
  });
}
