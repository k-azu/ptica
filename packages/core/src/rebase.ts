// Rebases a proposal, a list of operations written for an earlier version, onto the operations committed since.
// proposal-contract.integration.test.ts states what rebasing promises and marks where this file does not keep it yet.
//
// Changes made on both sides are not resolved automatically but returned as conflicts. A proposal needs approval, so
// the user sees the conflict and decides.

import { applyOperation, OperationError } from "./apply.ts";
import { elementAssetIds, fillAssetIds, surfaceAssetIds } from "./asset-references.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck, Paragraph, SlideElement } from "./drawing-view.ts";
import { elementIds } from "./element-traits.ts";
import { mapFlowLayout } from "./flow-layout.ts";
import { fragmentLength, mapTextPosition } from "./text.ts";

/** 確定済みの操作と、その逆操作。逆操作から削除された内容が分かる。 */
export interface CommittedOperation {
  op: Operation;
  inverse: Operation[];
}

export interface Conflict {
  /** 提案の何番目の操作か。 */
  index: number;
  code: "target-deleted" | "concurrent-edit" | "text-overlap";
  message: string;
}

export type RebaseResult = { ok: true; operations: Operation[] } | { ok: false; conflicts: Conflict[] };

/**
 * current は concurrent をすべて適用した後の文書。提案がスライドやグループを削除するとき、
 * その中の要素（ユーザーが変更・追加したもの）を知るために使う。
 * 提案内の先行する移動・追加・削除も反映して、実際に削除される子孫を調べる。
 */
export function rebase(proposal: Operation[], concurrent: CommittedOperation[], current: Deck): RebaseResult {
  // Nothing to transform against. The containment map below walks the whole document, which on every move of a drag
  // in a large document took longer than the rest of the proposal.
  if (!concurrent.length) return { ok: true, operations: [...proposal] };
  let structure = current;
  let contents = containedIds(structure);
  const conflicts: Conflict[] = [];
  let others = concurrent.map((c) => ({ ...c }));
  const out: Operation[] = [];
  // 並び順の添字を載せ直すため、提案が見ていた版（base）と最新版のそれぞれに、提案の操作を順に反映した文書を持つ。
  let order = concurrent.length ? orderWorlds(current, concurrent) : undefined;

  proposal.forEach((original, index) => {
    let op = original;
    const next: CommittedOperation[] = [];
    for (const c of others) {
      const result = transformPair(op, c, index, contents);
      if ("conflict" in result) {
        conflicts.push(result.conflict);
        next.push(c);
        continue;
      }
      op = result.proposal;
      next.push(result.concurrent);
    }
    if (order && !conflicts.length) {
      if (changesOrder(original) && changesOrder(op)) op = withIndex(op, rebaseIndex(original, op, order.base, order.latest));
      // 提案内の追加・削除・移動も兄弟の並びを変えるので、後続の操作のために両方の文書へ反映する。
      if (changesOrder(op) || op.type === "deleteSlide" || op.type === "deleteElement") order = advanceWorlds(order, original, op);
    }
    out.push(op);
    others = next;
    if (!conflicts.length && changesContainment(op)) {
      try {
        structure = applyOperation(structure, op).deck;
        contents = containedIds(structure);
      } catch (error) {
        // 不正な対象などの診断は Editor の適用処理に任せる。rebase は文書を確定しない。
        if (!(error instanceof OperationError)) throw error;
      }
    }
  });
  return conflicts.length ? { ok: false, conflicts: dedupe(conflicts) } : { ok: true, operations: out };
}

// ---------------------------------------------------------------------------
// 並び順の添字
//
// 挿入・移動の添字は「その位置にあった兄弟の前」という意味に読み替え、最新版でその兄弟の位置を求める。
// 同時に兄弟が追加・削除・移動されても、提案が意図した前後関係を保つ。同じ位置への挿入は確定済みの方を先にする。

interface OrderWorlds {
  /** 提案が見ていた版に、提案の先行する操作を反映した文書。 */
  base: Deck;
  /** 最新版に、載せ直した提案の先行する操作を反映した文書。 */
  latest: Deck;
}

/** 確定済みの操作の逆操作を後ろから適用して、提案が見ていた版を求める。求められなければ添字は載せ直さない。 */
function orderWorlds(current: Deck, concurrent: CommittedOperation[]): OrderWorlds | undefined {
  let base = current;
  try {
    for (const c of concurrent.toReversed()) for (const inverse of c.inverse) base = applyOperation(base, inverse).deck;
  } catch (error) {
    if (!(error instanceof OperationError)) throw error;
    return undefined;
  }
  return { base, latest: current };
}

function advanceWorlds(worlds: OrderWorlds, original: Operation, rebased: Operation): OrderWorlds | undefined {
  try {
    return { base: applyOperation(worlds.base, original).deck, latest: applyOperation(worlds.latest, rebased).deck };
  } catch (error) {
    // 不正な操作の診断は Editor の適用処理に任せる。以降の添字は載せ直さない。
    if (!(error instanceof OperationError)) throw error;
    return undefined;
  }
}

type OrderOperation = Extract<Operation, { type: "insertSlide" | "moveSlide" | "insertElement" | "moveElement" }>;

function changesOrder(op: Operation): op is OrderOperation {
  return op.type === "insertSlide" || op.type === "moveSlide" || op.type === "insertElement" || op.type === "moveElement";
}

/** 挿入先の兄弟のIDの並び。移動では、移動する対象自身を除いた並び（適用時と同じ）。 */
function siblings(deck: Deck, op: OrderOperation): string[] | undefined {
  if (op.type === "insertSlide" || op.type === "moveSlide")
    return deck.slides.map((s) => s.id).filter((id) => op.type !== "moveSlide" || id !== op.slideId);
  const slide = deck.slides.find((s) => s.id === op.slideId);
  if (!slide) return undefined;
  let list: SlideElement[] | undefined = slide.elements;
  if (op.parentId !== null) {
    const parent = findElement(slide.elements, op.parentId);
    list = parent?.type === "group" ? parent.children : undefined;
  }
  return list?.map((el) => el.id).filter((id) => op.type !== "moveElement" || id !== op.elementId);
}

function findElement(list: SlideElement[], id: string): SlideElement | undefined {
  for (const el of list) {
    if (el.id === id) return el;
    if (el.type === "group") {
      const found = findElement(el.children, id);
      if (found) return found;
    }
  }
  return undefined;
}

function rebaseIndex(original: OrderOperation, rebased: OrderOperation, base: Deck, latest: Deck): number {
  const before = siblings(base, original);
  const after = siblings(latest, rebased);
  if (!before || !after) return rebased.index;
  const index = Math.min(original.index, before.length);
  // 直後にあった兄弟（消えていれば、その次）の前に置く。後ろに残る兄弟がなければ、直前の兄弟の後ろ、それもなければ末尾。
  for (const id of before.slice(index)) {
    const position = after.indexOf(id);
    if (position >= 0) return position;
  }
  for (const id of before.slice(0, index).toReversed()) {
    const position = after.indexOf(id);
    if (position >= 0) return position + 1 + countNewAfter(after, position, before);
  }
  return after.length;
}

/** after[position] の後ろに続く、提案が見ていなかった兄弟の数（確定済みの挿入を先にするため、その後ろに置く）。 */
function countNewAfter(after: string[], position: number, before: string[]): number {
  let count = 0;
  for (const id of after.slice(position + 1)) {
    if (before.includes(id)) break;
    count++;
  }
  return count;
}

function withIndex(op: OrderOperation, index: number): OrderOperation {
  return op.index === index ? op : { ...op, index };
}

function changesContainment(op: Operation): boolean {
  return (
    op.type === "insertSlide" ||
    op.type === "deleteSlide" ||
    op.type === "insertElement" ||
    op.type === "deleteElement" ||
    op.type === "moveElement"
  );
}

function dedupe(conflicts: Conflict[]): Conflict[] {
  const seen = new Set<string>();
  return conflicts.filter((c) => {
    const key = `${c.index} ${c.code} ${c.message}`;
    if (seen.has(key)) return false;
    seen.add(key);
    return true;
  });
}

type PairResult = { proposal: Operation; concurrent: CommittedOperation } | { conflict: Conflict };

function transformPair(p: Operation, c: CommittedOperation, index: number, contents: Map<string, string[]>): PairResult {
  const conflict = (code: Conflict["code"], message: string): PairResult => ({ conflict: { index, code, message } });

  // メタデータの対象を含む配列の置き換えは、古い値で上書きしないよう両方向で競合させる。
  const metadataStructureConflict = (a: Operation, b: Operation): boolean => {
    if (a.type !== "setMetadata") return false;
    const target = a.target;
    if (target.kind === "section") return b.type === "setDeckProps" && "sections" in b.props;
    if (target.kind !== "tableRow" && target.kind !== "tableColumn" && target.kind !== "tableCell") return false;
    if (!("elementId" in b) || b.elementId !== target.elementId) return false;
    if (b.type === "insertTableAxis" || b.type === "deleteTableAxis") return true;
    const key = target.kind === "tableRow" ? "rows" : target.kind === "tableColumn" ? "columns" : "cells";
    return b.type === "setElementProps" && key in b.props;
  };
  if (metadataStructureConflict(p, c.op) || metadataStructureConflict(c.op, p))
    return conflict("concurrent-edit", "The structure that contains the metadata target was changed concurrently.");

  const tableAxis = (op: Operation) => op.type === "insertTableAxis" || op.type === "deleteTableAxis" || op.type === "setTableAxisSize";
  if ("elementId" in p && "elementId" in c.op && p.elementId === c.op.elementId && (tableAxis(p) || tableAxis(c.op))) {
    if (tableAxis(p) && tableAxis(c.op)) {
      const a = p as Extract<Operation, { axisId: string }>,
        b = c.op as Extract<Operation, { axisId: string }>;
      if (a.axisId === b.axisId || (a.type !== "setTableAxisSize" && b.type !== "setTableAxisSize"))
        return conflict("concurrent-edit", "Edits to the same table row, column, or structure overlap.");
      if (a.type === "insertTableAxis" && b.type === "deleteTableAxis" && a.beforeId === b.axisId)
        return conflict("target-deleted", "The row or column to insert before was deleted.");
    } else {
      const other = tableAxis(p) ? c.op : p;
      const structural = tableAxis(p) ? p.type !== "setTableAxisSize" : c.op.type !== "setTableAxisSize";
      if (
        (other.type === "setElementProps" && ["cells", "rows", "columns", "frame"].some((key) => key in other.props)) ||
        (structural && "cellId" in other)
      )
        return conflict("concurrent-edit", "Edits to the table structure or dimensions overlap.");
    }
  }

  // セルの配列の置き換え（結合・行列の追加削除・セル書式）は、同じ表へのどの編集とも競合させる。
  // 構造が変わった後に、別のセルへ誤って適用することを防ぐ。セルの本文の編集はセルのIDで独立に扱う。
  const replacesCells = (op: Operation) => op.type === "setElementProps" && "cells" in op.props;
  if ((replacesCells(p) || replacesCells(c.op)) && "elementId" in p && "elementId" in c.op && p.elementId === c.op.elementId)
    return conflict("concurrent-edit", "Edits to the same table overlap. Read the latest version again.");

  // Replacing the child list of a group writes every descendant at once, so it conflicts with any change to the group
  // or to an element that is or was inside it. Otherwise a stale list would bring back deleted children and undo edits.
  if (replacesChildren(p)) {
    const inside = groupContents(p.elementId, contents, p.props.children);
    if (affectedIds(c.op, c.inverse).some((id) => inside.has(id)))
      return conflict("concurrent-edit", `The group or its contents were changed concurrently: ${p.elementId}`);
  }
  if (replacesChildren(c.op)) {
    const previous = c.inverse.flatMap((inverse) => (replacesChildren(inverse) ? inverse.props.children : []));
    const inside = groupContents(c.op.elementId, contents, [...c.op.props.children, ...previous]);
    if (affectedIds(p).some((id) => inside.has(id)))
      return conflict("concurrent-edit", `The contents of the group were replaced concurrently: ${c.op.elementId}`);
  }

  // 1. 削除された対象を参照していないか
  const deleted = deletedIds(c);
  for (const id of referencedIds(p)) {
    if (deleted.has(id)) return conflict("target-deleted", `The target was deleted: ${id}`);
  }
  // Deleting an asset conflicts with a concurrent edit that started using it.
  if (p.type === "deleteAsset" && assetReferences(c.op).includes(p.assetId))
    return conflict("concurrent-edit", `The asset to delete was used concurrently: ${p.assetId}`);
  // Putting an element into a group names the group's slide, so it conflicts with moving the group, or a group that
  // contains it, to another slide.
  if ((p.type === "insertElement" || p.type === "moveElement") && p.parentId && c.op.type === "moveElement") {
    const moved = c.op.elementId;
    const from = c.inverse.find((inverse) => inverse.type === "moveElement")?.slideId;
    if (from !== c.op.slideId && (p.parentId === moved || contents.get(moved)?.includes(p.parentId)))
      return conflict("concurrent-edit", `The group was moved to another slide concurrently: ${p.parentId}`);
  }

  // 2. 同じ対象の同じ属性を変えていないか
  const layoutTouches = c.inverse.flatMap((inverse) =>
    inverse.type === "setSlideProps" && Object.hasOwn(inverse.props, "layout")
      ? [{ kind: "slide", target: inverse.slideId, prop: "layout" }]
      : [],
  );
  // A committed setElementProps can change more properties than it names, such as clearing a connector path when the
  // routing changes. Its inverse lists every property it changed.
  const impliedTouches = c.inverse.flatMap((inverse) =>
    inverse.type === "setElementProps"
      ? Object.keys(inverse.props).map((prop) => ({ kind: "element", target: inverse.elementId, prop }))
      : [],
  );
  const touch = conflictingTouch(touches(p, contents), [...touches(c.op), ...layoutTouches, ...impliedTouches]);
  if (touch?.kind === "deleted") return conflict("concurrent-edit", `The target to delete was changed concurrently: ${touch.target}`);
  if (touch) return conflict("concurrent-edit", `Changed concurrently: ${describeTouch(touch)}`);

  // 3. テキストの範囲の位置合わせ
  const pr = textRange(p);
  const cr = textRange(c.op);
  if (pr && cr && pr.target === cr.target) {
    if (pr.format && cr.format) {
      // 書式同士は、同じ文字の同じ属性を変えたときだけ競合とする。
      const shared = [...pr.styleKeys].filter((k) => cr.styleKeys.has(k));
      if (shared.length && Math.max(pr.from, cr.from) < Math.min(pr.to, cr.to)) {
        return conflict("concurrent-edit", `The same characters were formatted concurrently: ${pr.target} (${shared.join(", ")})`);
      }
      return { proposal: p, concurrent: c };
    }
    if (overlaps(pr, cr)) return conflict("text-overlap", `The same text range was changed concurrently: ${pr.target}`);
    return {
      // 同じ位置への挿入は、確定済みの方を先にする。
      proposal: withRange(p, mapRange(pr, cr, "after")),
      concurrent: { ...c, op: withRange(c.op, mapRange(cr, pr, "before")) },
    };
  }
  return { proposal: p, concurrent: c };
}

// ---------------------------------------------------------------------------
// 操作が参照・変更するもの

/** スライドとグループのIDから、その中にある要素（入れ子も含む）のIDへの対応。 */
function containedIds(deck: Deck): Map<string, string[]> {
  const map = new Map<string, string[]>();
  const visit = (el: SlideElement): string[] => {
    if (el.type !== "group") return [el.id];
    const inner = el.children.flatMap(visit);
    map.set(el.id, inner);
    return [el.id, ...inner];
  };
  for (const slide of deck.slides) map.set(slide.id, slide.elements.flatMap(visit));
  return map;
}

type SetElementProps = Extract<Operation, { type: "setElementProps" }>;

/** A setElementProps that replaces the whole child list of a group. */
function replacesChildren(op: Operation): op is SetElementProps & { props: { children: SlideElement[] } } {
  return op.type === "setElementProps" && op.props.children !== undefined;
}

/** The group, its current descendants and every element in the given child lists (for example, the list it replaced). */
function groupContents(groupId: string, contents: Map<string, string[]>, children: readonly SlideElement[]): Set<string> {
  return new Set([groupId, ...(contents.get(groupId) ?? []), ...children.flatMap(elementIds)]);
}

/**
 * The elements, slides and groups an operation changes or puts something into. With the inverse of a committed
 * operation, it also includes the groups that deleted or moved elements came from.
 */
function affectedIds(op: Operation, inverse: readonly Operation[] = []): string[] {
  // Text, cell and metadata targets start with the element ID followed by "/". IDs cannot contain "/".
  const ids = touches(op).map((touch) => touch.target.split("/")[0]!);
  for (const placed of [op, ...inverse])
    if ((placed.type === "insertElement" || placed.type === "moveElement") && placed.parentId) ids.push(placed.parentId);
  return ids;
}

/** Properties that applying setElementProps can change without naming them (see the element case in apply.ts). */
function impliedProps(props: SetElementProps["props"]): string[] {
  const implied: string[] = [];
  if (props.geometry !== undefined || props.routing !== undefined) implied.push("connectorPath");
  if (props.geometry !== undefined || props.adjustments !== undefined) implied.push("geometryExtension");
  return implied;
}

function deletedIds(c: CommittedOperation): Set<string> {
  const ids = new Set<string>();
  for (const inv of c.inverse) {
    if (c.op.type === "deleteElement" && inv.type === "insertElement") {
      for (const id of elementIds(inv.element)) ids.add(id);
    }
    if (c.op.type === "deleteSlide" && inv.type === "insertSlide") {
      ids.add(inv.slide.id);
      for (const id of inv.slide.elements.flatMap(elementIds)) ids.add(id);
    }
    if (c.op.type === "deleteAsset" && inv.type === "insertAsset") ids.add(inv.asset.id);
  }
  return ids;
}

function referencedIds(op: Operation): string[] {
  switch (op.type) {
    case "setMetadata":
      return op.target.kind === "deck"
        ? []
        : op.target.kind === "slide"
          ? [op.target.slideId]
          : op.target.kind === "section"
            ? [op.target.sectionId]
            : [op.target.elementId];
    case "insertSlide":
      return assetReferences(op);
    case "deleteSlide":
    case "moveSlide":
      return [op.slideId];
    case "setSlideProps": {
      const ids = [op.slideId, ...assetReferences(op)];
      if (op.props.layout)
        mapFlowLayout(op.props.layout, (id) => {
          ids.push(id);
          return id;
        });
      return ids;
    }
    case "insertElement":
      return [op.slideId, ...(op.parentId ? [op.parentId] : []), ...assetReferences(op)];
    case "moveElement":
      return [op.elementId, op.slideId, ...(op.parentId ? [op.parentId] : [])];
    case "setElementProps":
      return [op.elementId, ...assetReferences(op)];
    case "insertTableAxis":
    case "deleteTableAxis":
    case "setTableAxisSize":
    case "setCustomData":
    case "deleteElement":
    case "formatText":
    case "setTextBodyProps":
      return [op.elementId];
    case "setCustomFallback":
    case "setParagraphProps":
    case "replaceText":
      return [op.elementId, ...assetReferences(op)];
    case "setDeckProps":
      return assetReferences(op);
    case "insertAsset":
      return [];
    case "deleteAsset":
      return [op.assetId];
  }
}

/** The assets an operation makes the document refer to, including image fills, image bullets and SVG images. */
function assetReferences(op: Operation): string[] {
  const bullets = (paragraphs: readonly Paragraph[]) => paragraphs.flatMap((p) => (p.bullet.kind === "image" ? [p.bullet.assetId] : []));
  switch (op.type) {
    case "insertSlide":
      return surfaceAssetIds(op.slide);
    case "insertElement":
      return elementAssetIds(op.element);
    case "setElementProps": {
      const { assetId, vectorAssetId, fill, text, cells, children } = op.props;
      return [
        ...(assetId ? [assetId] : []),
        ...(vectorAssetId ? [vectorAssetId] : []),
        ...(fill ? fillAssetIds(fill) : []),
        ...bullets(text?.paragraphs ?? []),
        ...(cells ?? []).flatMap((cell) => [...fillAssetIds(cell.fill), ...bullets(cell.text.paragraphs)]),
        ...(children ?? []).flatMap(elementAssetIds),
      ];
    }
    case "setSlideProps":
      return op.props.background ? fillAssetIds(op.props.background) : [];
    case "setDeckProps":
      return [...(op.props.masters ?? []), ...(op.props.masterLayouts ?? [])].flatMap(surfaceAssetIds);
    case "setCustomFallback":
      return op.assetId ? [op.assetId] : [];
    case "setParagraphProps":
      return op.props.bullet?.kind === "image" ? [op.props.bullet.assetId] : [];
    case "replaceText":
      return bullets(op.paragraphs);
    default:
      return [];
  }
}

/** 操作が変更するもの。kind は変更の種類、target は対象のID、prop は属性（段落なら番号も含む）。 */
interface Touch {
  kind: string;
  target: string;
  prop?: string;
}

/** テキストの対象。IDに / は使えないため、セルと名前付き本文を区切りで識別する。 */
function textTarget(op: { elementId: string; cellId?: string | undefined; textSlot?: string | undefined }): string {
  if (op.textSlot !== undefined) return `${op.elementId}/slot/${op.textSlot}`;
  return op.cellId === undefined ? op.elementId : `${op.elementId}/${op.cellId}`;
}

/**
 * contents を渡すと、スライドやグループの削除を、その中の要素すべての削除としても扱う。
 * 提案の側だけに渡す（確定済みの削除は、deletedIds で target-deleted として扱う）。
 */
function touches(op: Operation, contents?: Map<string, string[]>): Touch[] {
  const deleted = (id: string): Touch[] => [id, ...(contents?.get(id) ?? [])].map((target) => ({ kind: "deleted", target }));
  const props = (kind: string, target: string, obj: object, prefix = "") =>
    Object.keys(obj).map((k) => ({ kind, target, prop: `${prefix}${k}` }));
  switch (op.type) {
    case "setMetadata": {
      const t = op.target;
      if (t.kind === "deck") return [{ kind: "deck", target: "deck", prop: "metadata" }];
      if (t.kind === "slide") return [{ kind: "slide", target: t.slideId, prop: "metadata" }];
      if (t.kind === "section") return [{ kind: "section", target: t.sectionId, prop: "metadata" }];
      if (t.kind === "element") return [{ kind: "element", target: t.elementId, prop: "metadata" }];
      const id = t.kind === "tableRow" ? t.rowId : t.kind === "tableColumn" ? t.columnId : t.cellId;
      return [{ kind: "metadata", target: `${t.elementId}/${t.kind}/${id}`, prop: "metadata" }];
    }
    case "insertTableAxis":
    case "deleteTableAxis":
    case "setTableAxisSize":
      return [{ kind: "element", target: op.elementId, prop: `axis:${op.axisId}` }];
    case "setCustomFallback":
      return [{ kind: "element", target: op.elementId, prop: "customFallback" }];
    case "setCustomData":
      return [{ kind: "element", target: op.elementId, prop: "customData" }];
    case "setSlideProps":
      return props("slide", op.slideId, op.props);
    case "setElementProps":
      return [
        ...props("element", op.elementId, op.props),
        ...impliedProps(op.props).map((prop) => ({ kind: "element", target: op.elementId, prop })),
        ...("text" in op.props ? [{ kind: "textWhole", target: op.elementId }] : []),
      ];
    case "deleteElement":
      return deleted(op.elementId);
    case "insertElement":
      return elementIds(op.element).map((target) => ({ kind: "element", target, prop: "position" }));
    case "moveElement":
      return [{ kind: "element", target: op.elementId, prop: "position" }];
    case "deleteSlide":
      return deleted(op.slideId);
    case "moveSlide":
      return [{ kind: "slide", target: op.slideId, prop: "position" }];
    case "replaceText":
      return [{ kind: "textReplace", target: textTarget(op) }];
    case "formatText":
      return [{ kind: "textFormat", target: textTarget(op) }];
    case "setParagraphProps":
      return [{ kind: "paraIndex", target: textTarget(op) }, ...props("paragraph", textTarget(op), op.props, `${op.index}.`)];
    case "setTextBodyProps":
      return props("textBody", textTarget(op), op.props);
    case "setDeckProps":
      return props("deck", "deck", op.props);
    default:
      return [];
  }
}

/**
 * 同じ対象への、種類の異なる変更同士の競合の規則（どちらの向きでも成り立つ）。
 * - deleted（要素・スライドの削除）は、その対象へのどの変更とも競合する。
 *   提案がスライドやグループを削除するときは、中の要素（ユーザーが追加・移動したものも含む）も対象になる
 * - textWhole（テキスト全体の差し替え）は、その図形のテキスト・段落・テキストボックスの変更と競合する
 * - paraIndex（段落番号で指す操作）は、段落の番号がずれうる置き換えと保守的に競合させる
 * - textReplace・textFormat 同士の範囲の重なりは、textRange で扱う
 */
const RULES: Record<string, string[]> = {
  textWhole: ["textWhole", "textReplace", "textFormat", "paraIndex", "paragraph", "textBody"],
  textReplace: ["paraIndex"],
};
/** 同じ種類でも、範囲で判定するため属性の一致では競合させない種類。 */
const RANGE_KINDS = new Set(["textReplace", "textFormat", "paraIndex"]);

function conflictingTouch(a: Touch[], b: Touch[]): Touch | undefined {
  // 要素の削除は、その要素のセルの本文（「表のID/セルのID」）への変更とも競合する。
  const within = (cell: string, element: string) => cell.startsWith(`${element}/`);
  for (const x of a) {
    for (const y of b) {
      if ((x.kind === "deleted" && within(y.target, x.target)) || (y.kind === "deleted" && within(x.target, y.target))) return x;
      if (x.target !== y.target) continue;
      if (x.kind === "deleted" || y.kind === "deleted") return x;
      if (RULES[x.kind]?.includes(y.kind) || RULES[y.kind]?.includes(x.kind)) return x;
      if (x.kind === y.kind && x.prop === y.prop && !RANGE_KINDS.has(x.kind)) return x;
    }
  }
  return undefined;
}

const describeTouch = (t: Touch) => `${t.target}${t.prop ? `.${t.prop}` : ""} (${t.kind})`;

// ---------------------------------------------------------------------------
// テキストの範囲

interface Range {
  /** textTarget の値。 */
  target: string;
  from: number;
  to: number;
  /** 置き換え後の長さ。 */
  length: number;
  format: boolean;
  /** formatText が変える書式の属性。 */
  styleKeys: Set<string>;
}

function textRange(op: Operation): Range | undefined {
  if (op.type === "replaceText") {
    return {
      target: textTarget(op),
      from: op.from,
      to: op.to,
      length: fragmentLength(op.paragraphs),
      format: false,
      styleKeys: new Set(),
    };
  }
  if (op.type === "formatText") {
    return {
      target: textTarget(op),
      from: op.from,
      to: op.to,
      length: op.to - op.from,
      format: true,
      styleKeys: new Set(Object.keys(op.style)),
    };
  }
  return undefined;
}

function overlaps(a: Range, b: Range): boolean {
  if (Math.max(a.from, b.from) < Math.min(a.to, b.to)) return true;
  // 一方の挿入位置が、もう一方の範囲の内側にある
  const inside = (pos: number, r: Range) => r.from < pos && pos < r.to;
  return (a.from === a.to && inside(a.from, b)) || (b.from === b.to && inside(b.from, a));
}

/**
 * Moves the range r to where it is after the change by. A range does not take in text inserted at either of its ends.
 * Between two insertions at the same position, tie says whether r goes before or after by.
 */
function mapRange(r: Range, by: Range, tie: "before" | "after"): Range {
  if (by.format) return r;
  const collapsed = r.from === r.to;
  return {
    ...r,
    from: mapTextPosition(r.from, by, collapsed && tie === "before" ? -1 : 1),
    to: mapTextPosition(r.to, by, collapsed && tie === "after" ? 1 : -1),
  };
}

function withRange(op: Operation, r: Range): Operation {
  if (op.type !== "replaceText" && op.type !== "formatText") return op;
  return { ...op, from: r.from, to: r.to };
}
