import { OperationError } from "./apply.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck, Section } from "./drawing-view.ts";
import { sameJson } from "./snapshot.ts";

const set = (sections: Section[] | null): Operation[] => [{ type: "setDeckProps", props: { sections } }];
/** 指定ページを先頭として、次のセクションまでを新しいセクションにする。 */
export function addSection(deck: Deck, id: string, name: string, slideId: string): Operation[] {
  const index = deck.slides.findIndex((s) => s.id === slideId);
  if (index < 0) throw new OperationError("not-found", "Slide not found.");
  const sections = (deck.sections ?? []).map((s) => ({ ...s, slideIds: [...s.slideIds] }));
  if (!sections.length) {
    const before = deck.slides.slice(0, index).map((s) => s.id);
    if (before.length) sections.push({ id: `${id.slice(0, 100)}-before`, name: "既定のセクション", slideIds: before });
    sections.push({ id, name, slideIds: deck.slides.slice(index).map((s) => s.id) });
  } else {
    const at = sections.findIndex((s) => s.slideIds.includes(slideId));
    const source = sections[at]!;
    const position = source.slideIds.indexOf(slideId);
    sections.splice(at + 1, 0, { id, name, slideIds: source.slideIds.splice(position) });
  }
  return set(sections);
}
export function renameSection(deck: Deck, id: string, name: string): Operation[] {
  if (!deck.sections?.some((s) => s.id === id)) throw new OperationError("not-found", "Section not found.");
  return set(deck.sections.map((s) => (s.id === id ? { ...s, name } : s)));
}
/** セクションの解除ではページを削除せず、前（先頭なら次）のセクションへ統合する。 */
export function removeSection(deck: Deck, id: string): Operation[] {
  const sections = (deck.sections ?? []).map((s) => ({ ...s, slideIds: [...s.slideIds] }));
  const at = sections.findIndex((s) => s.id === id);
  if (at < 0) throw new OperationError("not-found", "Section not found.");
  if (sections.length === 1) return set(null);
  const removed = sections.splice(at, 1)[0]!;
  const target = sections[Math.max(0, at - 1)]!;
  target.slideIds = deck.slides.filter((s) => target.slideIds.includes(s.id) || removed.slideIds.includes(s.id)).map((s) => s.id);
  return set(sections);
}
/** 区切りと所属ページをまとめて削除する。removeSectionはページを残す操作。 */
export function deleteSection(deck: Deck, id: string): Operation[] {
  const section = deck.sections?.find((s) => s.id === id);
  if (!section) throw new OperationError("not-found", "Section not found.");
  const rest = deck.sections!.filter((s) => s.id !== id);
  return [...section.slideIds.map((slideId) => ({ type: "deleteSlide" as const, slideId })), ...set(rest.length ? rest : null)];
}
export function moveSection(deck: Deck, id: string, index: number): Operation[] {
  const sections = [...(deck.sections ?? [])],
    at = sections.findIndex((s) => s.id === id);
  if (at < 0) throw new OperationError("not-found", "Section not found.");
  const section = sections.splice(at, 1)[0]!;
  sections.splice(Math.max(0, Math.min(sections.length, index)), 0, section);
  const desired = sections.flatMap((s) => s.slideIds),
    order = deck.slides.map((s) => s.id),
    operations: Operation[] = [];
  for (const [i, slideId] of desired.entries()) {
    const from = order.indexOf(slideId);
    if (from === i) continue;
    order.splice(from, 1);
    order.splice(i, 0, slideId);
    operations.push({ type: "moveSlide", slideId, index: i });
  }
  return [...operations, ...set(sections)];
}

/** ページだけを動かす通常操作でも連続した所属を保つ。明示したセクション変更とUndoの逆操作はそのまま使う。 */
export function sectionOperations(before: Deck, after: Deck, operations: readonly Operation[]): Operation[] {
  if (
    !before.sections?.length ||
    before.slides === after.slides ||
    operations.some((op) => op.type === "setDeckProps" && "sections" in op.props)
  )
    return [];
  if (!operations.some((op) => ["moveSlide", "insertSlide", "deleteSlide"].includes(op.type))) return [];
  const ids = after.slides.map((s) => s.id),
    present = new Set(ids);
  const owner = new Map(before.sections.flatMap((s) => s.slideIds.filter((id) => present.has(id)).map((id) => [id, s.id] as const)));
  const contiguous = () => {
    const seen = new Set<string>();
    let last: string | undefined;
    for (const id of ids) {
      const section = owner.get(id);
      if (!section) continue;
      if (section !== last && seen.has(section)) return false;
      seen.add(section);
      last = section;
    }
    return true;
  };
  if (!contiguous()) for (const op of operations) if (op.type === "moveSlide") owner.delete(op.slideId);
  for (const [i, id] of ids.entries())
    if (!owner.has(id))
      owner.set(
        id,
        owner.get(ids[i - 1] ?? "") ??
          ids
            .slice(i + 1)
            .map((id) => owner.get(id))
            .find(Boolean) ??
          before.sections[0]!.id,
      );
  const sections = (after.sections ?? before.sections).map((s) => ({ ...s, slideIds: ids.filter((id) => owner.get(id) === s.id) }));
  sections.sort(
    (a, b) => (a.slideIds.length ? ids.indexOf(a.slideIds[0]!) : Infinity) - (b.slideIds.length ? ids.indexOf(b.slideIds[0]!) : Infinity),
  );
  return sameJson(sections, after.sections) ? [] : set(sections);
}

/** テンプレートなど一部のページだけを保存するとき、範囲外の参照を落とす。 */
export function subsetSections(deck: Deck, slideIds: readonly string[]): Section[] {
  const sections = (deck.sections ?? [])
    .map((s) => ({ ...s, slideIds: slideIds.filter((id) => s.slideIds.includes(id)) }))
    .filter((s) => s.slideIds.length);
  sections.sort((a, b) => slideIds.indexOf(a.slideIds[0]!) - slideIds.indexOf(b.slideIds[0]!));
  return sections.flatMap((s) => s.slideIds).every((id, i) => id === slideIds[i]) ? sections : [];
}
