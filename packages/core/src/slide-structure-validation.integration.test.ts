// スライドの追加・削除の後の検証を、変わったスライドだけで済ませても、文書全体を検証した場合と
// 同じエラーになることを、IDの重なり・セクション・独自要素を含むランダムな変更で確かめる。
import { describe, expect, it } from "vitest";
import { applyOperation } from "./apply.ts";
import type { Operation } from "./drawing-operations.ts";
import type { CustomElement, Deck, Slide } from "./drawing-view.ts";
import { Editor } from "./editor.ts";
import { createEmptyDeck, createFrame, createGroup, createShape, createSlide } from "./factory.ts";
import { addStandardMaster } from "./masters.ts";
import { addSection } from "./sections.ts";
import { createTable } from "./table.ts";
import { type Diagnostic, validateDeck, validateSlideChanges } from "./validate.ts";

// Validates the changed slides and the whole deck after each of many edits to compare the results.
// It takes over a second in a full run, so give it room under concurrent load.
const HEAVY_TEST_TIMEOUT = 15_000;

const errors = (diagnostics: Diagnostic[]) =>
  diagnostics
    .filter((d) => d.severity === "error")
    .map((d) => `${d.code}`)
    .sort();

const custom = (id: string, ref?: string): CustomElement => ({
  type: "custom",
  id,
  name: "独自",
  role: "none",
  description: "",
  frame: createFrame(0, 0, 10, 10),
  extension: "test:x",
  dataVersion: 1,
  data: {},
  references: { assets: {}, elements: ref ? { target: ref } : {} },
});

function base(withCustom: boolean): Deck {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "asset", kind: "image", mimeType: "image/png", uri: "data:,", pixelWidth: 1, pixelHeight: 1 });
  for (let s = 0; s < 6; s++)
    deck.slides.push(
      createSlide(`s${s}`, [
        createShape(`e${s}`, "rect", createFrame(0, 0, 10, 10)),
        ...(s === 2 ? [createTable(`t${s}`, createFrame(0, 0, 2000, 2000), 1, 1)] : []),
        ...(withCustom && s === 4 ? [custom("c4", "e3")] : []),
      ]),
    );
  const editor = new Editor(deck);
  for (const operations of [addStandardMaster(editor.deck, "master"), addSection(editor.deck, "sec", "本文", "s0")])
    expect(editor.transact({ operations }).ok).toBe(true);
  return editor.deck;
}

/** 既存のIDと重なりうる候補。新しいスライドの要素・スライドのIDに使う。 */
function candidates(deck: Deck): string[] {
  const table = deck.slides[2]!.elements.find((el) => el.type === "table")!;
  const masterElement = deck.masters![0]!.elements[0]!.id;
  return ["fresh-a", "fresh-b", "e1", "s3", "asset", "sec", "master", masterElement, table.type === "table" ? table.rows[0]!.id : "x"];
}

describe("スライドの追加・削除の後の検証", () => {
  for (const owner of ["slide", "master", "layout"] as const)
    it.each(["element", "group", "slide-replacement"] as const)(
      `${owner}の独自要素が参照する要素を消す%s操作は拒否し、文書と履歴を保つ`,
      (kind) => {
        const deck = structuredClone(base(false));
        const target = deck.slides[3]!;
        if (kind === "group") target.elements = [createGroup("group", target.elements)];
        const source = owner === "slide" ? deck.slides[4]! : owner === "master" ? deck.masters![0]! : deck.masterLayouts![0]!;
        source.elements.push(custom("reference", "e3"));
        const editor = new Editor(deck);
        const before = editor.deck;
        const operations: Operation[] =
          kind === "slide-replacement"
            ? [
                { type: "deleteSlide", slideId: target.id },
                { type: "insertSlide", index: 3, slide: createSlide(target.id) },
              ]
            : [{ type: "deleteElement", elementId: kind === "group" ? "group" : "e3" }];
        let after = before;
        const changed = new Set<string>();
        for (const operation of operations) {
          const result = applyOperation(after, operation);
          after = result.deck;
          for (const id of result.changes.slides) changed.add(id);
        }
        expect(errors(validateDeck(after))).toEqual(["missing-element-reference"]);
        expect(errors(validateSlideChanges(after, [...changed], before))).toEqual(errors(validateDeck(after)));
        const result = editor.transact({ operations });
        expect(result.ok ? [] : errors(result.errors)).toEqual(["missing-element-reference"]);
        expect(editor.deck).toBe(before);
        expect(editor.version).toBe(0);
        expect(editor.undo()).toBeNull();
      },
    );

  it("参照元と参照先を一緒に削除でき、Undo/Redoでも文書の参照を保つ", () => {
    const editor = new Editor(base(true));
    const before = editor.deck;
    expect(
      editor.transact({
        operations: [
          { type: "deleteElement", elementId: "e3" },
          { type: "deleteElement", elementId: "c4" },
        ],
      }).ok,
    ).toBe(true);
    const deleted = editor.deck;
    expect(errors(validateDeck(deleted))).toEqual([]);
    expect(editor.undo()?.ok).toBe(true);
    expect(editor.deck).toEqual(before);
    expect(editor.redo()?.ok).toBe(true);
    expect(editor.deck).toEqual(deleted);
  });

  for (const withCustom of [false, true])
    it(
      `変わったスライドだけを調べても、文書全体の検証と同じエラーになる（独自要素${withCustom ? "あり" : "なし"}）`,
      {
        timeout: HEAVY_TEST_TIMEOUT,
      },
      () => {
        let random = withCustom ? 11 : 5;
        const next = (n: number) => {
          random = (random * 1103515245 + 12345) % 2147483648;
          return random % n;
        };
        let checked = 0;
        for (let round = 0; round < 120; round++) {
          const deck = base(withCustom);
          const ids = candidates(deck);
          const ops: Operation[] = [];
          const kind = next(3);
          if (kind === 0 || kind === 2) {
            const slide: Slide = createSlide(next(4) ? `new${round}` : ids[next(ids.length)]!, [
              createShape(ids[next(ids.length)]!, "rect", createFrame(0, 0, 10, 10)),
            ]);
            ops.push({ type: "insertSlide", index: next(deck.slides.length + 1), slide });
          }
          if (kind === 1 || kind === 2) ops.push({ type: "deleteSlide", slideId: deck.slides[next(deck.slides.length)]!.id });
          let current = deck;
          let slides: string[] = [];
          try {
            for (const op of ops) {
              const result = applyOperation(current, op);
              current = result.deck;
              slides = [...new Set([...slides, ...result.changes.slides])];
            }
          } catch {
            continue;
          }
          expect(errors(validateSlideChanges(current, slides, deck)), JSON.stringify(ops)).toEqual(errors(validateDeck(current)));
          checked++;
        }
        expect(checked).toBeGreaterThan(60);
      },
    );

  it("Editorでのスライドの追加は、他のスライド・原本・アセット・セクションと重なるIDを拒否する", () => {
    const deck = base(false);
    const editor = new Editor(deck);
    for (const id of candidates(deck).slice(2)) {
      const result = editor.transact({
        operations: [{ type: "insertSlide", index: 0, slide: createSlide("added", [createShape(id, "rect", createFrame(0, 0, 1, 1))]) }],
      });
      expect(result.ok ? [] : result.errors.map((e) => e.code), id).toContain("duplicate-id");
    }
    const ok = editor.transact({
      operations: [
        { type: "insertSlide", index: 3, slide: createSlide("added", [createShape("unique", "rect", createFrame(0, 0, 1, 1))]) },
      ],
    });
    expect(ok.ok).toBe(true);
  });

  it("追加・削除では変わったスライドだけを調べ、削除で独自要素の参照が壊れうるときは文書全体を調べる", () => {
    // 変わっていないスライドの警告（タイトルが複数）は、文書全体を調べたときだけ出る。
    const warnings = (deck: Deck, op: Operation) => {
      const result = applyOperation(deck, op);
      const partial = validateSlideChanges(result.deck, result.changes.slides, deck).some((d) => d.code === "multiple-titles");
      const whole = validateDeck(result.deck).some((d) => d.code === "multiple-titles");
      return { partial, whole };
    };
    const titled = (withCustom: boolean) => {
      // セクションへの所属の更新は Editor が同じ変更に加える。ここでは操作だけを適用するので、セクションを外す。
      const { sections: _, ...deck } = structuredClone(base(withCustom)) as Deck;
      deck.slides[5]!.elements.push(
        createShape("title-a", "rect", createFrame(0, 0, 1, 1), { role: "title" }),
        createShape("title-b", "rect", createFrame(0, 0, 1, 1), { role: "title" }),
      );
      return new Editor(deck).deck;
    };
    const insert: Operation = {
      type: "insertSlide",
      index: 1,
      slide: createSlide("added", [createShape("unique", "rect", createFrame(0, 0, 1, 1))]),
    };
    expect(warnings(titled(false), insert)).toEqual({ partial: false, whole: true });
    expect(warnings(titled(false), { type: "deleteSlide", slideId: "s1" })).toEqual({ partial: false, whole: true });
    expect(warnings(titled(true), insert)).toEqual({ partial: false, whole: true });
    expect(warnings(titled(true), { type: "deleteSlide", slideId: "s1" })).toEqual({ partial: true, whole: true });
  });
});
