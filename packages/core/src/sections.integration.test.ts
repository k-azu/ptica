import {
  addSection,
  createEmptyDeck,
  createSlide,
  deleteSection,
  Editor,
  moveSection,
  type Operation,
  removeSection,
  renameSection,
  validateDeck,
} from "@ptica/core/app-api";
import { expect, it } from "vitest";

function setup() {
  const deck = createEmptyDeck();
  deck.slides = Array.from({ length: 6 }, (_, i) => createSlide(`s${i}`));
  const e = new Editor(deck);
  expect(e.transact({ operations: addSection(e.deck, "sec", "本文", "s2") }).ok).toBe(true);
  return e;
}
const run = (e: Editor, operations: Operation[]) => expect(e.transact({ operations }).ok).toBe(true);
it("区切りのみの解除と、セクション内のページを含む削除を区別し、Undo/Redoで復元する", () => {
  const e = setup(),
    before = e.deck;
  run(e, deleteSection(e.deck, "sec"));
  expect(e.deck.slides.map((s) => s.id)).toEqual(["s0", "s1"]);
  expect(e.deck.sections).toHaveLength(1);
  const after = e.deck;
  expect(e.undo()?.ok).toBe(true);
  expect(e.deck).toEqual(before);
  expect(e.redo()?.ok).toBe(true);
  expect(e.deck).toEqual(after);
  run(e, deleteSection(e.deck, e.deck.sections![0]!.id));
  expect(e.deck.slides).toEqual([]);
  expect(e.deck.sections).toBeUndefined();
  expect(e.undo()?.ok).toBe(true);
  expect(e.deck).toEqual(after);
});
it("空セクションも移動・削除でき、作成は次の区切りで止まる", () => {
  const e = setup();
  run(e, addSection(e.deck, "later", "後半", "s4"));
  run(e, addSection(e.deck, "middle", "途中", "s3"));
  expect(e.deck.sections!.find((s) => s.id === "middle")!.slideIds).toEqual(["s3"]);
  run(e, [{ type: "setDeckProps", props: { sections: [{ id: "empty", name: "空", slideIds: [] }, ...e.deck.sections!] } }]);
  const before = e.deck;
  run(e, moveSection(e.deck, "empty", 2));
  expect(e.deck.sections![2]!.id).toBe("empty");
  run(e, deleteSection(e.deck, "empty"));
  expect(e.deck.slides).toEqual(before.slides);
  expect(e.undo()?.ok).toBe(true);
  expect(e.undo()?.ok).toBe(true);
  expect(e.deck).toEqual(before);
});
it("作成・名前変更・全体移動・解除でもスライドを失わない", () => {
  const e = setup();
  run(e, renameSection(e.deck, "sec", "本文変更"));
  run(e, moveSection(e.deck, "sec", 0));
  expect(e.deck.slides.map((s) => s.id)).toEqual(["s2", "s3", "s4", "s5", "s0", "s1"]);
  expect(e.deck.sections![0]!.name).toBe("本文変更");
  run(e, removeSection(e.deck, "sec"));
  expect(e.deck.slides).toHaveLength(6);
  expect(e.deck.sections).toHaveLength(1);
});
it("追加・削除・セクションをまたぐ移動の所属を更新し、Undo/Redoで復元する", () => {
  const e = setup(),
    before = e.deck;
  run(e, [{ type: "moveSlide", slideId: "s0", index: 4 }]);
  expect(e.deck.sections![1]!.slideIds).toContain("s0");
  run(e, [{ type: "insertSlide", index: 3, slide: createSlide("new") }]);
  expect(e.deck.sections![1]!.slideIds).toContain("new");
  run(e, [{ type: "deleteSlide", slideId: "s1" }]);
  expect(e.deck.sections!.flatMap((s) => s.slideIds)).not.toContain("s1");
  const after = e.deck;
  for (let i = 0; i < 3; i++) expect(e.undo()?.ok).toBe(true);
  expect(e.deck).toEqual(before);
  for (let i = 0; i < 3; i++) expect(e.redo()?.ok).toBe(true);
  expect(e.deck).toEqual(after);
});
it.each([1, 8, 19])("ページ操作のランダム列でも所属と履歴を保持: %i", (seed) => {
  const e = setup(),
    before = e.deck,
    start = e.version;
  let n = seed;
  for (let i = 0; i < 40; i++) {
    n = (Math.imul(n, 1664525) + 1013904223) >>> 0;
    run(
      e,
      n % 3 === 0
        ? moveSection(e.deck, e.deck.sections![n % e.deck.sections!.length]!.id, n % 2)
        : [{ type: "moveSlide", slideId: e.deck.slides[n % 6]!.id, index: (n >>> 8) % 6 }],
    );
    expect(validateDeck(e.deck)).toEqual([]);
  }
  const after = e.deck;
  const steps = e.version - start;
  for (let i = 0; i < steps; i++) expect(e.undo()?.ok).toBe(true);
  expect(e.deck).toEqual(before);
  for (let i = 0; i < steps; i++) expect(e.redo()?.ok).toBe(true);
  expect(e.deck).toEqual(after);
});
