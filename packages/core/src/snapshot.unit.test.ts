import { expect, it } from "vitest";
import { copyJson, freezeSnapshot, isSnapshot, sameJson } from "./snapshot.ts";

it("JSONの深いコピーと凍結は元データを変更せず、特殊なキーも保持する", () => {
  const source = JSON.parse('{"__proto__":{"value":1},"nested":[{"text":"元の値"}]}');
  const copy = freezeSnapshot(copyJson(source));
  expect(copy).toEqual(source);
  expect(Object.getPrototypeOf(copy)).toBe(Object.prototype);
  expect(Object.hasOwn(copy, "__proto__")).toBe(true);
  source.nested[0].text = "変更";
  Object.getOwnPropertyDescriptor(source, "__proto__")!.value.value = 2;
  expect(copy.nested[0].text).toBe("元の値");
  expect(Object.getOwnPropertyDescriptor(copy, "__proto__")!.value.value).toBe(1);
  expect(Object.isFrozen(copy.nested[0])).toBe(true);
  expect(Object.isFrozen(source)).toBe(false);
  expect(freezeSnapshot(copy)).toBe(copy);
});

it("JSONの値として比べ、キーの順序と値が undefined の項目は区別しない", () => {
  expect(sameJson({ a: 1, b: { c: [1, 2] } }, { b: { c: [1, 2] }, a: 1 })).toBe(true);
  expect(sameJson({ a: 1, b: undefined }, { a: 1 })).toBe(true);
  expect(sameJson({ a: 1 }, { a: 1, b: undefined })).toBe(true);
  expect(sameJson(undefined, undefined)).toBe(true);
  expect(sameJson({ a: null }, { a: undefined })).toBe(false);
  expect(sameJson({ a: null }, {})).toBe(false);
  expect(sameJson([1, 2], [2, 1])).toBe(false);
  expect(sameJson([1], { 0: 1 })).toBe(false);
  expect(sameJson({ a: [1] }, { a: [1, 2] })).toBe(false);
  expect(sameJson("1", 1)).toBe(false);
  // 結果は JSON.stringify で書き出した値の比較と一致する（キーの順序を除く）。
  const cases: [unknown, unknown][] = [
    [{ x: { y: 1, z: undefined } }, { x: { y: 1 } }],
    [{ x: [{ y: 1 }] }, { x: [{ y: 2 }] }],
    [{ x: 0 }, { x: -0 }],
    [{}, []],
  ];
  for (const [a, b] of cases) expect(sameJson(a, b)).toBe(JSON.stringify(a) === JSON.stringify(b));
});

it("freezes every nested value", () => {
  const deck = freezeSnapshot(
    copyJson({ slides: [{ id: "s", elements: [{ id: "e", frame: { x: 0 }, text: { paragraphs: [{ runs: [] }] } }] }] }),
  );
  const slide = deck.slides[0]!,
    element = slide.elements[0]!;
  for (const value of [deck, deck.slides, slide, element, element.frame, element.text.paragraphs[0]!]) {
    expect(Object.isFrozen(value)).toBe(true);
    expect(isSnapshot(value)).toBe(true);
  }
});

it("takes only a value frozen all the way down as one that cannot change", () => {
  const inner = { x: 0 };
  const outer = Object.freeze({ list: Object.freeze([inner]) });
  expect(isSnapshot(outer)).toBe(false);
  Object.freeze(inner);
  expect(isSnapshot(outer)).toBe(true);
  // A value can hold the same object in several places.
  let shared: object = Object.freeze({});
  for (let i = 0; i < 64; i++) shared = Object.freeze({ a: shared, b: shared });
  expect(isSnapshot(shared)).toBe(true);
});
