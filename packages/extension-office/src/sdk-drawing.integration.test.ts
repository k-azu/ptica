// SDKの Editor は「基本値＋拡張データ」の保存用の文書を正本にし、描画用の文書で計算した操作を保存用へ戻す。
// その変換を、描画属性・枠・文字・表・グループ・原本を混ぜたランダムな操作列で確かめる。
import type { Deck as StoredDeck } from "@ptica/core";
import { applyOperation, insertText } from "@ptica/core/engine";
import { createSlideSdk } from "@ptica/sdk";
import { describe, expect, it, vi } from "vitest";
import { getTextBody, textLength } from "./app-api.ts";
import { resolveOfficeDrawing, storeOfficeDrawing } from "./drawing.ts";
import { officeExtension } from "./index.ts";
import {
  addStandardMaster,
  createEmptyDeck,
  createFrame,
  createGroup,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  type Deck,
  deleteTableAxis,
  type Fill,
  insertTableAxis,
  moveBy,
  type Operation,
  type SlideElement,
  setTableCellProps,
  upsertSlideMaster,
} from "./model.ts";
import { validation } from "./validation.ts";

// Replays a long random operation sequence and checks every undo and redo.
// It takes over a second in a full run, so give it room under concurrent load.
const HEAVY_TEST_TIMEOUT = 15_000;

function rng(seed: number) {
  return () => {
    seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
    return seed / 2 ** 32;
  };
}

function initialView(): Deck {
  let deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s1", [
      createShape("star", "star5", createFrame(100000, 100000, 1200000, 1200000), { adjustments: { adj: 19098 } }),
      createTextBox("t1", createFrame(1500000, 100000, 3000000, 800000), createTextBody([createParagraph([createTextRun("本文")])])),
      createTable("tbl", createFrame(100000, 2000000, 3000000, 1200000), 2, 2),
      createGroup("g1", [
        createShape("g1a", "rect", createFrame(4000000, 2000000, 800000, 600000)),
        createShape("g1b", "triangle", createFrame(5000000, 2000000, 800000, 600000)),
      ]),
    ]),
    createSlide("s2", [createShape("plain", "rect", createFrame(200000, 200000, 1000000, 1000000))]),
  );
  for (const op of addStandardMaster(deck, "m1")) deck = applyOperation(deck, op).deck;
  return deck;
}

function randomFill(rand: () => number): Fill {
  const int = (max: number) => Math.floor(rand() * (max + 1));
  const stops = [
    { position: 0, color: { kind: "theme" as const, value: "accent1" as const } },
    { position: 100000, color: { kind: "rgb" as const, value: "FF8800" } },
  ];
  const kind = int(4);
  if (kind === 0) return { kind: "solid", color: { kind: "rgb", value: "336699" } };
  if (kind === 1) return { kind: "gradient", angle: int(21599999), scaled: false, stops };
  // Office拡張でだけ表せる指定。保存時は基本のグラデーション＋拡張データになる。
  if (kind === 2)
    return {
      kind: "gradient",
      angle: 0,
      scaled: false,
      path: { kind: "rect", focus: { left: 50000, top: 50000, right: 50000, bottom: 50000 } },
      stops,
      tileRect: { left: 50000, top: 50000, right: 50000, bottom: 50000 },
    };
  if (kind === 3) return { kind: "gradient", angle: int(21599999), scaled: true, stops, flip: "xy", rotWithShape: false };
  return { kind: "none" };
}

/** 描画用の文書に対して1手を作る。操作は前の手を適用した後の文書を基準にする。 */
function randomOperations(deck: Deck, rand: () => number): Operation[] {
  const pick = <T>(xs: T[]): T => xs[Math.floor(rand() * xs.length)]!;
  const int = (max: number) => Math.floor(rand() * (max + 1));
  const all = (elements: SlideElement[]): SlideElement[] =>
    elements.flatMap((el) => (el.type === "group" ? [el, ...all(el.children)] : [el]));
  const elements = deck.slides.flatMap((slide) => all(slide.elements));
  const shapes = elements.filter((el) => el.type === "shape");
  const texts = shapes.filter((el) => el.text);
  const tables = elements.filter((el) => el.type === "table");
  const id = () => `n${Math.floor(rand() * 1e9)}`;
  switch (int(13)) {
    case 0:
      return shapes.length ? [{ type: "setElementProps", elementId: pick(shapes).id, props: { fill: randomFill(rand) } }] : [];
    case 1: {
      if (!shapes.length) return [];
      const geometry = pick(["rect", "ellipse", "star5", "heart", "roundRect"] as const);
      return [
        {
          type: "setElementProps",
          elementId: pick(shapes).id,
          props: { geometry, adjustments: geometry === "star5" ? { adj: int(50000) } : {} },
        },
      ];
    }
    case 2:
      return shapes.length ? moveBy(deck, [pick(shapes).id], int(100000) - 50000, int(100000) - 50000) : [];
    case 3: {
      const slide = pick(deck.slides);
      const element = createShape(
        id(),
        pick(["rect", "chevron", "ellipse"] as const),
        createFrame(int(1000000), int(1000000), 500000, 500000),
        {
          fill: randomFill(rand),
        },
      );
      return [{ type: "insertElement", slideId: slide.id, parentId: null, index: int(slide.elements.length), element }];
    }
    case 4: {
      const slide = pick(deck.slides);
      const group = createGroup(id(), [
        createShape(id(), "pentagon", createFrame(int(1000000), 0, 400000, 400000), { fill: randomFill(rand) }),
        createShape(id(), "rect", createFrame(int(1000000), 500000, 400000, 400000), { fill: randomFill(rand) }),
      ]);
      return [{ type: "insertElement", slideId: slide.id, parentId: null, index: 0, element: group }];
    }
    case 5: {
      const candidates = elements.filter((el) => el.id !== "tbl" && el.id !== "t1");
      return candidates.length > 1 ? [{ type: "deleteElement", elementId: pick(candidates).id }] : [];
    }
    case 6: {
      if (!tables.length) return [];
      const table = pick(tables);
      return setTableCellProps(deck, table.id, pick(table.cells).id, { fill: randomFill(rand) });
    }
    case 7:
      return [{ type: "setSlideProps", slideId: pick(deck.slides).id, props: { background: randomFill(rand) } }];
    case 8: {
      const slide = createSlide(id(), [createShape(id(), "cloud", createFrame(0, 0, 900000, 900000), { fill: randomFill(rand) })]);
      slide.background = randomFill(rand);
      return [{ type: "insertSlide", index: int(deck.slides.length + 1), slide }];
    }
    case 9:
      return deck.slides.length > 1
        ? rand() < 0.5
          ? [{ type: "deleteSlide", slideId: pick(deck.slides).id }]
          : [{ type: "moveSlide", slideId: pick(deck.slides).id, index: int(deck.slides.length - 1) }]
        : [];
    case 10: {
      const master = deck.masters?.[0];
      return master ? upsertSlideMaster(deck, { ...master, background: randomFill(rand) }) : [];
    }
    case 11: {
      if (!texts.length) return [];
      const el = pick(texts);
      const length = textLength(el.text!);
      return rand() < 0.5
        ? insertText(deck, { elementId: el.id }, int(length), pick(["a", "日本", "\n"]))
        : [{ type: "formatText", elementId: el.id, from: 0, to: length, style: { bold: rand() < 0.5, size: pick([1200, 1800]) } }];
    }
    case 12: {
      if (!tables.length) return [];
      const table = pick(tables);
      if (table.rows.length > 1 && rand() < 0.4) return deleteTableAxis(deck, table.id, "row", pick(table.rows).id);
      return insertTableAxis(deck, table.id, rand() < 0.5 ? "row" : "column", id(), null, 300000);
    }
    default: {
      // 要素をグループの中へ移す。
      const group = elements.find((el) => el.type === "group");
      const slide = deck.slides.find((s) => all(s.elements).some((el) => el.id === group?.id));
      const loose = slide?.elements.filter((el) => el.type === "shape" && el.id !== "t1");
      return group && slide && loose?.length
        ? [{ type: "moveElement", elementId: pick(loose).id, slideId: slide.id, parentId: group.id, index: 0 }]
        : [];
    }
  }
}

const applyAll = <T extends Deck>(deck: T, operations: Operation[]) => operations.reduce((d, op) => applyOperation(d, op).deck as T, deck);
const json = (value: unknown) => JSON.parse(JSON.stringify(value));
/** 保存したJSONとして等しいことを確かめる。文字列が同じなら、文書全体の深い比較を省く。 */
function expectSameJson(actual: unknown, expected: unknown, message?: string) {
  const [a, b] = [JSON.stringify(actual), JSON.stringify(expected)];
  if (a !== b) expect(JSON.parse(a), message).toEqual(JSON.parse(b));
}

describe("SDK経由のEditorで、保存用と描画用の文書の変換を保つ", () => {
  it.each([
    {
      name: "検証器",
      code: "long-title",
      override: {
        validate(view: Deck) {
          const diagnostics = officeExtension.drawing.validate(view);
          if (textLength(getTextBody(view, "t1")) > 4)
            diagnostics.push({ severity: "error", code: "long-title", message: "見出しは4文字以内です", path: ["slides", 0] });
          return diagnostics;
        },
      },
    },
    {
      name: "描画変換",
      code: "textbox-geometry",
      override: {
        resolve(document: Deck) {
          const view = officeExtension.drawing.resolve(document);
          if (textLength(getTextBody(view, "t1")) <= 4) return view;
          // 星形にテキストボックスを指定すると、描画文書の検証で拒否する。
          return applyOperation(view, { type: "setElementProps", elementId: "star", props: { textBox: true } }).deck;
        },
      },
    },
  ])("$nameを差し替えたOffice拡張は、5文字になる提案と編集を再検証する", ({ override, code }) => {
    const sdk = createSlideSdk({ ...officeExtension, drawing: { ...officeExtension.drawing, ...override } });
    const editor = sdk.createEditor(sdk.storeDocument(initialView()));
    expect(editor.transact({ operations: insertText(editor.deck, { elementId: "t1" }, 2, "追記") }).ok).toBe(true);
    const before = editor.deck;
    const operations = insertText(before, { elementId: "t1" }, 4, "分");
    const errors = expect.arrayContaining([expect.objectContaining({ code })]);
    expect(editor.propose({ baseVersion: editor.version, operations })).toMatchObject({ preview: null, errors });
    expect(editor.transact({ operations })).toMatchObject({ ok: false, errors });
    expect(editor.deck).toBe(before);
  });

  it("本文だけの連続編集はCoreの検証で確定し、文書の設定を変えるとOfficeの検証も行う", () => {
    const sdk = createSlideSdk(officeExtension);
    const editor = sdk.createEditor(sdk.storeDocument(initialView()));
    const validate = vi.spyOn(validation.checks, "deck");
    try {
      for (let i = 0; i < 2; i++) {
        expect(editor.transact({ operations: insertText(editor.deck, { elementId: "t1" }, i, "あ") }).ok).toBe(true);
      }
      const invalidBullet = createParagraph([], { bullet: { kind: "image", assetId: "missing", size: 75000 } });
      expect(
        editor.transact({
          operations: [{ type: "replaceText", elementId: "t1", from: 0, to: 0, paragraphs: [createParagraph([]), invalidBullet] }],
        }),
      ).toMatchObject({
        ok: false,
        errors: expect.arrayContaining([expect.objectContaining({ code: "missing-asset" })]),
      });
      expect(validate).not.toHaveBeenCalled();
      expect(editor.transact({ operations: [{ type: "setMetadata", target: { kind: "deck" }, metadata: { title: "新しい題" } }] }).ok).toBe(
        true,
      );
      expect(validate).toHaveBeenCalled();
    } finally {
      validate.mockRestore();
    }
  });

  it("本文編集から導出した操作に不正なOffice図形があると、一括で拒否する", () => {
    const sdk = createSlideSdk(officeExtension);
    const editor = sdk.createEditor(sdk.storeDocument(initialView()), {
      deriveOperations: () => [{ type: "setElementProps", elementId: "star", props: { textBox: true } }],
    });
    const before = editor.deck;
    expect(editor.transact({ operations: insertText(before, { elementId: "t1" }, 0, "あ") })).toMatchObject({
      ok: false,
      errors: expect.arrayContaining([expect.objectContaining({ code: "textbox-geometry" })]),
    });
    expect(editor.deck).toBe(before);
  });

  it("別のスライドの警告を編集後も返し、保存値では有効でも描画すると不正な提案・編集を拒否する", () => {
    const sdk = createSlideSdk(officeExtension);
    const deck = initialView();
    deck.slides[1]!.elements[0]!.role = "title";
    deck.slides[1]!.elements.push(createShape("title2", "rect", createFrame(0, 0, 200, 200), { role: "title" }));
    const editor = sdk.createEditor(sdk.storeDocument(deck));
    const edit = editor.transact({ operations: insertText(editor.deck, { elementId: "t1" }, 0, "あ") });
    expect(edit).toMatchObject({
      ok: true,
      diagnostics: expect.arrayContaining([expect.objectContaining({ code: "multiple-titles", path: ["slides", 1] })]),
    });

    const clearTitle = editor.transact({ operations: [{ type: "setElementProps", elementId: "title2", props: { role: "none" } }] });
    expect(clearTitle).toMatchObject({ ok: true, diagnostics: [] });
    expect(editor.transact({ operations: insertText(editor.deck, { elementId: "t1" }, 0, "い") })).toMatchObject({
      ok: true,
      diagnostics: [],
    });
    expect(editor.undo()?.ok).toBe(true);
    expect(editor.undo()?.ok).toBe(true);
    expect(editor.transact({ operations: insertText(editor.deck, { elementId: "t1" }, 0, "う") })).toMatchObject({
      ok: true,
      diagnostics: expect.arrayContaining([expect.objectContaining({ code: "multiple-titles", path: ["slides", 1] })]),
    });
    const before = editor.deck;
    // 保存形状は矩形なので、星形を解決した後の検証だけがこのテキストボックスを拒否できる。
    const operations: Operation[] = [{ type: "setElementProps", elementId: "star", props: { textBox: true } }];
    const errors = expect.arrayContaining([expect.objectContaining({ code: "textbox-geometry" })]);
    expect(editor.propose({ baseVersion: editor.version, operations })).toMatchObject({ preview: null, errors });
    expect(editor.transact({ operations })).toMatchObject({ ok: false, errors });
    expect(editor.deck).toBe(before);
  });

  it("複数の描画拡張を組み合わせた編集では、別のスライドに及ぶ投影も検証する", () => {
    const sdk = createSlideSdk(officeExtension, {
      id: "example.projection",
      drawing: {
        store: (view) => view,
        resolve: (view) =>
          textLength(getTextBody(view, "t1")) > 2
            ? {
                ...view,
                slides: view.slides.map((slide, index) =>
                  index === 1 ? { ...slide, elements: [createShape("invalid", "rect", createFrame(0, 0, -1, 10))] } : slide,
                ),
              }
            : view,
      },
    });
    const editor = sdk.createEditor(sdk.storeDocument(initialView()));
    const before = editor.deck;
    expect(editor.transact({ operations: insertText(editor.deck, { elementId: "t1" }, 0, "あ") })).toMatchObject({
      ok: false,
      errors: expect.arrayContaining([expect.objectContaining({ path: ["slides", 1, "elements", 0, "frame", "cx"] })]),
    });
    expect(editor.deck).toBe(before);
  });

  it("枚数を超える位置への挿入は、保存用の操作でも末尾に図形を含むスライドを追加する", () => {
    const sdk = createSlideSdk(officeExtension);
    const editor = sdk.createEditor(sdk.storeDocument(initialView()));
    const slide = createSlide("last", [createShape("last-star", "star5", createFrame(0, 0, 500000, 500000))]);
    const operations = editor.storeDrawingOperations([{ type: "insertSlide", index: 99, slide }]);
    expect(operations[0]).toMatchObject({ slide: { id: "last", elements: [{ geometry: "rect" }] } });
    expect(editor.transact({ operations }).ok).toBe(true);
    expect(editor.drawingDeck().slides.at(-1)).toEqual(slide);
    expect(editor.undo()?.ok).toBe(true);
    expect(editor.deck.slides.map((s) => s.id)).toEqual(["s1", "s2"]);
  });

  it.each([1, 2, 3, 4, 5, 6, 7, 8])("ランダムな操作列を往復し、Undo/Redoで復元する（seed %i）", { timeout: HEAVY_TEST_TIMEOUT }, (seed) => {
    const rand = rng(seed);
    const sdk = createSlideSdk(officeExtension);
    const editor = sdk.createEditor(storeOfficeDrawing(initialView()) as StoredDeck);
    const initial = editor.deck;
    // ホストへの同期と同じく、通知されたJSONの操作列だけで同じ保存用の文書に至る。
    let replica = json(initial) as Deck;
    editor.subscribe((event) => {
      for (const op of json(event.operations) as Operation[]) replica = applyOperation(replica, op).deck;
    });
    let committed = 0;
    for (let step = 0; step < 120; step++) {
      const document = editor.deck as Deck,
        view = editor.drawingDeck() as Deck;
      const operations = randomOperations(view, rand);
      if (!operations.length) continue;
      const stored = editor.storeDrawingOperations(operations as never) as Operation[];
      // 保存用へ戻した操作の結果が、描画用で適用した結果を保存した形と一致する。
      expectSameJson(
        applyAll(document, stored),
        storeOfficeDrawing(applyAll(view, operations)),
        `step ${step}: ${operations.map((op) => op.type).join(",")}`,
      );
      const result = editor.transact({ operations: stored as never });
      if (!result.ok) continue;
      committed++;
      // 確定時に導出された操作（原本の変更に追従するレイアウトなど）も含め、描画用の文書は保存用の文書を解決した形と一致する。
      expectSameJson(editor.drawingDeck(), resolveOfficeDrawing(editor.deck as Deck));
      // 保存用の文書は、解決して保存し直しても変わらない。
      expectSameJson(storeOfficeDrawing(resolveOfficeDrawing(editor.deck as Deck)), editor.deck);
    }
    expect(committed).toBeGreaterThan(60);
    const final = editor.deck;
    while (editor.canUndo) expect(editor.undo()?.ok).toBe(true);
    expect(editor.deck).toEqual(initial);
    while (editor.canRedo) expect(editor.redo()?.ok).toBe(true);
    expect(editor.deck).toEqual(final);
    expect(JSON.stringify(replica)).toBe(JSON.stringify(editor.deck));
  });
});

it("stores a document without checking it when the Editor checks it next", () => {
  const sdk = createSlideSdk(officeExtension);
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"), createSlide("s"));
  expect(() => sdk.storeDocument(deck)).toThrow("Duplicate ID");
  const stored = sdk.storeDocument(deck, { validate: false });
  expect(stored.slides).toHaveLength(2);
  expect(() => sdk.createEditor(stored)).toThrow("duplicate-id");
});
