// Replaces the workspace paths in the image contents of propose_edits with the assetIds of the imported images. The
// import, the placement, the deletion of an old image and a change of stacking order then form one proposal, so that the
// user never approves an intermediate state.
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

/** The image paths in a proposal, without duplicates, in order of appearance. */
export function imagePaths(edits: unknown[]): string[] {
  const found = new Set<string>();
  mapImagePaths(edits, (node, path) => {
    found.add(path);
    return node;
  });
  return [...found];
}

/**
 * Replaces paths with assetIds and puts the registration of the images in `register` at the start of the edits. The
 * other paths are registered elsewhere in the same proposal, such as in the edits every alternative shares.
 */
export function withImportedImages(
  edits: unknown[],
  assets: ReadonlyMap<string, ImportedImage>,
  assetCount: number,
  register: readonly string[] = [...assets.keys()],
): unknown[] {
  const replaced = mapImagePaths(edits, ({ path: _, ...node }, path) => {
    const { raster, vector } = assets.get(path)!;
    return { ...node, assetId: raster.id, ...(vector ? { vectorAssetId: vector.id } : {}) };
  });
  const all = register.flatMap((path) => {
    const { raster, vector } = assets.get(path)!;
    return vector ? [vector, raster] : [raster];
  });
  return [...all.map((asset, i) => ({ type: "insertAsset", index: assetCount + i, asset })), ...replaced];
}

/** The edits the host added at the start of the proposal's own edit lists, and how to name one of its own. */
export interface ImportedEdits {
  /** Registrations added at the start of the edits that every alternative shares. */
  common: number;
  /** Registrations added at the start of each alternative's own edits. */
  variants?: readonly number[];
  /** Names an edit that the host built itself, rather than imported, for an error in one. */
  name?: (index: number) => string;
}

const shift = (index: number, offset: number) => (index >= offset ? index - offset : undefined);
/**
 * Maps the positions in an error (index, edits[N] and variants[B].edits[N] in the message and the paths of diagnostics)
 * back to the edits that the AI sent, by the edits that the host added at the start of each list. An error in an edit
 * that the host added gets no number; it names that edit instead.
 */
export function originalEditPositions<T extends Record<string, unknown>>(body: T, added: ImportedEdits): T {
  const { common, variants = [], name = () => "Register imported image" } = added;
  /** The edits the host added before the ones the AI sent in this list: the common edits or one alternative's own. */
  const ahead = (branch: number | undefined) => (branch === undefined ? common : (variants[branch] ?? 0));
  if (!common && !variants.some((count) => count)) return body;
  const out: Record<string, unknown> = { ...body };
  // Only the message names the alternative that an error belongs to, so read it before mapping index.
  let failed: { offset: number; host: boolean } | undefined;
  if (typeof body.error === "string")
    out.error = body.error.replace(/(?:variants\[(\d+)\]\.)?edits\[(\d+)\]( ?)/gu, (_, b: string | undefined, n: string, space: string) => {
      const branch = b === undefined ? undefined : Number(b);
      const index = shift(Number(n), ahead(branch));
      // An alternative applies the common edits before its own, so both counts stand before an edit of its own.
      failed ??= { offset: branch === undefined ? common : common + ahead(branch), host: index === undefined };
      if (index === undefined) return name(Number(n));
      return branch === undefined ? `edits[${index}]${space}` : `variants[${branch}].edits[${index}]${space}`;
    });
  if (typeof body.index === "number") {
    const index = failed?.host ? undefined : shift(body.index, failed?.offset ?? common);
    if (index === undefined) delete out.index;
    else out.index = index;
  }
  if (Array.isArray(body.diagnostics))
    out.diagnostics = body.diagnostics.map((d: unknown) => {
      if (!record(d) || !Array.isArray(d.path)) return d;
      const branch = d.path[0] === "variants" && typeof d.path[1] === "number" ? d.path[1] : undefined;
      const head = d.path.slice(0, branch === undefined ? 1 : 3);
      const position = d.path[head.length];
      if (head[head.length - 1] !== "edits" || typeof position !== "number") return d;
      const index = shift(position, ahead(branch));
      // Positions inside edits that the AI did not send are not shown.
      return index === undefined ? { ...d, path: [] } : { ...d, path: [...head, index, ...d.path.slice(head.length + 1)] };
    });
  return out as T;
}
