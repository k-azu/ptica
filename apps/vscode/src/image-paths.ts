// propose_editsの画像の内容に書かれたワークスペースのpathを、取り込んだ画像のassetIdへ置き換える。
// 取り込み・配置・旧画像の削除・重なり順の変更を、途中の状態を承認させずに一つの編集案にまとめるため。
import type { ImageAsset } from "@ptica/extension-office/model";

export interface ImportedImage {
  raster: ImageAsset;
  vector?: ImageAsset;
}

type RecordValue = Record<string, unknown>;
const record = (value: unknown): value is RecordValue => value !== null && typeof value === "object" && !Array.isArray(value);

// 拡張のinputとmetadataは利用側のJSON。画像を置けるコマンドのフィールドだけをたどる。
function mapImagePaths(edits: unknown[], image: (node: RecordValue, path: string) => unknown): unknown[] {
  const content = (node: unknown) => {
    if (!record(node) || node.type !== "image" || typeof node.path !== "string") return node;
    if (node.assetId !== undefined) throw new Error("For an image, supply exactly one of assetId and path.");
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

/** 編集案に含まれる画像のpath（重複なし、出現順）。 */
export function imagePaths(edits: unknown[]): string[] {
  const found = new Set<string>();
  mapImagePaths(edits, (node, path) => {
    found.add(path);
    return node;
  });
  return [...found];
}

/** pathをassetIdへ置き換え、取り込んだ画像の登録を編集案の先頭に置く。 */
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
 * ホストが先頭に足した編集（offset件）の分だけ、誤りの位置（index・文言のedits[N]・diagnosticsのpath）を
 * AIが送った編集の番号へ戻す。ホストが足した編集自体の誤りは番号を返さず、hostEditの名前で示す。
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
      // AIが送っていない編集の中の位置は示さない。
      return index === undefined ? { ...d, path: [] } : { ...d, path: ["edits", index, ...d.path.slice(2)] };
    });
  return out as T;
}
