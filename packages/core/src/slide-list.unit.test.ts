import {
  allSlidesHidden,
  canResetSlideLayouts,
  createEmptyDeck,
  createSlide,
  type Deck,
  nextSlideSelection,
  type SlideSelection,
  slideMoveTargets,
  toggleSlidesHidden,
} from "@ptica/core/engine";
import { expect, it } from "vitest";

const order = ["a", "b", "c", "d"];
const state = (selected: string[], anchor: string | undefined, active: number): SlideSelection => ({
  selected: new Set(selected),
  anchor,
  active,
});
const ids = (selection: SlideSelection) => [...selection.selected].sort();

it("通常の押下は単一選択にし、基点を移す", () => {
  const next = nextSlideSelection(order, state(["a", "b"], "a", 0), 2);
  expect(ids(next)).toEqual(["c"]);
  expect(next).toMatchObject({ anchor: "c", active: 2 });
});

it("preserveは選択済みのスライドの選択を保つ", () => {
  expect(ids(nextSlideSelection(order, state(["a", "b"], "a", 0), 1, { preserve: true }))).toEqual(["a", "b"]);
  expect(ids(nextSlideSelection(order, state(["a", "b"], "a", 0), 3, { preserve: true }))).toEqual(["d"]);
});

it("Ctrlは追加・解除し、解除で表示先を選択に残るスライドへ移す", () => {
  const added = nextSlideSelection(order, state(["a"], "a", 0), 2, { toggle: true });
  expect(ids(added)).toEqual(["a", "c"]);
  expect(added).toMatchObject({ anchor: "c", active: 2 });
  const removed = nextSlideSelection(order, state(["a", "c"], "c", 2), 2, { toggle: true });
  expect(ids(removed)).toEqual(["a"]);
  expect(removed.active).toBe(0);
  const keeps = nextSlideSelection(order, state(["a", "b", "c"], "a", 0), 2, { toggle: true });
  expect(keeps.active).toBe(0);
});

it("Shiftは基点からの範囲を選び、基点を保つ", () => {
  const next = nextSlideSelection(order, state(["b"], "b", 1), 3, { range: true });
  expect(ids(next)).toEqual(["b", "c", "d"]);
  expect(next).toMatchObject({ anchor: "b", active: 3 });
  expect(ids(nextSlideSelection(order, next, 0, { range: true }))).toEqual(["a", "b"]);
});

it("Ctrl+Shiftは今の選択へ範囲を加える", () => {
  expect(ids(nextSlideSelection(order, state(["a"], "c", 2), 3, { range: true, toggle: true }))).toEqual(["a", "c", "d"]);
});

it("基点が消えていたら表示中のスライドを基点にする", () => {
  const next = nextSlideSelection(order, state(["b"], "gone", 1), 2, { range: true });
  expect(ids(next)).toEqual(["b", "c"]);
  expect(next.anchor).toBe("b");
});

it("範囲外の位置は丸め、空の一覧では選択を空にする", () => {
  expect(nextSlideSelection(order, state(["a"], "a", 0), 99).active).toBe(3);
  expect(nextSlideSelection(order, state(["a"], "a", 0), -5).active).toBe(0);
  expect(ids(nextSlideSelection([], state(["a"], "a", 0), 0))).toEqual([]);
});

it("入力の選択を変更しない", () => {
  const current = state(["a"], "a", 0);
  nextSlideSelection(order, current, 1, { toggle: true });
  expect(ids(current)).toEqual(["a"]);
});

function deck(): Deck {
  const value = createEmptyDeck();
  value.slides = order.map((id) => createSlide(id));
  return value;
}

it("前後への移動先は選択の両端から求める", () => {
  expect(slideMoveTargets(deck(), ["b", "c"])).toEqual({ previous: 0, next: 4 });
  expect(slideMoveTargets(deck(), ["a"])).toEqual({ previous: 0, next: 2 });
  expect(slideMoveTargets(deck(), ["d"])).toEqual({ previous: 2, next: 4 });
});

it("非表示の切り替えは1枚でも表示中なら全部隠す", () => {
  const value = deck();
  value.slides[0] = { ...value.slides[0]!, hidden: true };
  expect(allSlidesHidden(value, ["a"])).toBe(true);
  expect(allSlidesHidden(value, ["a", "b"])).toBe(false);
  expect(toggleSlidesHidden(value, ["a", "b"])).toEqual([
    { type: "setSlideProps", slideId: "a", props: { hidden: true } },
    { type: "setSlideProps", slideId: "b", props: { hidden: true } },
  ]);
  expect(toggleSlidesHidden(value, ["a"])).toEqual([{ type: "setSlideProps", slideId: "a", props: { hidden: null } }]);
});

it("レイアウトのないスライドを含むとリセットできない", () => {
  const value = deck();
  expect(canResetSlideLayouts(value, [])).toBe(false);
  expect(canResetSlideLayouts(value, ["a"])).toBe(false);
  value.slides[0] = { ...value.slides[0]!, masterLayoutId: "layout" };
  expect(canResetSlideLayouts(value, ["a"])).toBe(true);
  expect(canResetSlideLayouts(value, ["a", "b"])).toBe(false);
});
