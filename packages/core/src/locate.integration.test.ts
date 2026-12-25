// The index of where elements are, kept for each frozen slide, layout and master, gives what a search through the document
// gives. Checked with nested groups and a series of random edits.
import { describe, expect, it } from "vitest";
import { applyOperation, type ElementLocation, locateElement } from "./apply.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck, SlideElement } from "./drawing-view.ts";
import { Editor } from "./editor.ts";
import { createEmptyDeck, createFrame, createGroup, createShape, createSlide } from "./factory.ts";
import { surfaces } from "./surface.ts";

/** A plain search to compare with, which gives the first element in the order of the document. */
function naive(deck: Deck, id: string): ElementLocation | undefined {
  const visit = (list: SlideElement[], prefix: number[], parentId: string | null): Omit<ElementLocation, "surface"> | undefined => {
    for (const [i, el] of list.entries()) {
      if (el.id === id) return { path: [...prefix, i], element: el, parentId };
      if (el.type === "group") {
        const found = visit(el.children, [...prefix, i], el.id);
        if (found) return found;
      }
    }
    return undefined;
  };
  for (const surface of surfaces(deck)) {
    const found = visit(surface.elements, [], null);
    if (found) return { surface, ...found };
  }
  return undefined;
}

function sample(): Deck {
  const deck = createEmptyDeck();
  const shape = (id: string, x = 0) => createShape(id, "rect", createFrame(x, 0, 1000, 1000));
  for (let s = 0; s < 4; s++)
    deck.slides.push(
      createSlide(`s${s}`, [
        shape(`a${s}`),
        createGroup(`g${s}`, [shape(`b${s}`), createGroup(`h${s}`, [shape(`c${s}`), shape(`d${s}`, 2000)])]),
        shape(`e${s}`, 3000),
      ]),
    );
  const background = { kind: "none" } as const;
  deck.masters = [{ id: "m", name: "Master", background, elements: [shape("am"), createGroup("gm", [shape("bm")])] }];
  deck.masterLayouts = [{ id: "l", masterId: "m", name: "Layout", background, elements: [createGroup("gl", [shape("bl")]), shape("al")] }];
  return deck;
}

const ids = (deck: Deck) => [...JSON.stringify(deck).matchAll(/"id":"([^"]+)"/g)].map((m) => m[1]!).concat(["missing"]);

describe("locateElement", () => {
  it("凍結済みの文書で、入れ子のグループを含めて素朴な探索と同じ場所を返す", () => {
    const deck = new Editor(sample()).deck;
    for (const id of ids(deck)) expect(locateElement(deck, id)).toEqual(naive(deck, id));
    // 2回目は索引から返す。返した経路を書き換えても、次の結果に影響しない。
    const first = locateElement(deck, "d2")!;
    first.path.push(99);
    expect(locateElement(deck, "d2")).toEqual(naive(deck, "d2"));
  });

  it("組み立て中（未凍結）のスライドと、編集後のスライドでも素朴な探索と同じ場所を返す", () => {
    const raw = sample();
    for (const id of ids(raw)) expect(locateElement(raw, id)).toEqual(naive(raw, id));
    const editor = new Editor(sample());
    let random = 7;
    const next = (n: number) => {
      random = (random * 1103515245 + 12345) % 2147483648;
      return random % n;
    };
    for (let step = 0; step < 60; step++) {
      const deck = editor.deck;
      const all = ids(deck).filter((id) => /^[a-e]\d/.test(id) && locateElement(deck, id));
      const id = all[next(all.length)]!;
      const target = deck.slides[next(deck.slides.length)]!;
      const ops: Operation[] = [
        { type: "moveElement", elementId: id, slideId: target.id, parentId: null, index: next(target.elements.length + 1) },
        { type: "setElementProps", elementId: id, props: { name: `n${step}` } },
        {
          type: "insertElement",
          slideId: target.id,
          parentId: null,
          index: 0,
          element: createShape(`x${step}`, "rect", createFrame(0, 0, 1, 1)),
        },
      ];
      const op = ops[next(ops.length)]!;
      // 適用直後の未凍結の文書（Editor の内部で検証に使う段階）でも一致する。
      const applied = applyOperation(deck, op).deck;
      for (const known of ids(applied)) expect(locateElement(applied, known)).toEqual(naive(applied, known));
      expect(editor.transact({ operations: [op] }).ok).toBe(true);
      for (const known of ids(editor.deck)) expect(locateElement(editor.deck, known)).toEqual(naive(editor.deck, known));
      if (step % 7 === 6) editor.undo();
    }
  });
});
