import {
  addConnector,
  addImage,
  addSlide,
  addStandardMaster,
  addTable,
  addTextBox,
  align,
  applyOperation,
  type ChangeEvent,
  changeTableAxis,
  clearTableCells,
  createEmptyDeck,
  createFrame,
  createGroup,
  createLine,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  type Deck,
  degrees,
  deleteText,
  distribute,
  distributeTableAxis,
  duplicateElements,
  duplicateSlide,
  Editor,
  fitTableRows,
  type GroupElement,
  getTextBody,
  groupElements,
  insertLineBreak,
  insertText,
  locateElement,
  mergeTableCells,
  moveBy,
  moveLineEnd,
  type Operation,
  type Proposal,
  pasteTableTsv,
  reflowSlide,
  reorderElements,
  replaceTextRange,
  resetConnectorRoute,
  resizeShape,
  resizeTable,
  resizeTableAxis,
  rotateElement,
  type ShapeElement,
  type SlideElement,
  setConnectorKind,
  setDefaultMasterLayout,
  setElementFrame,
  setPlainText,
  setTableBorders,
  splitTableCell,
  type TableBorder,
  type TableBorderTarget,
  type TableElement,
  textLength,
  ungroupElements,
  validateDeck,
  visualBounds,
} from "@ptica/core/engine";
import { describe, expect, it, vi } from "vitest";
import { setPageNumbering, setSlideNumberVisibility } from "./page-numbering.ts";

function sampleDeck(): Deck {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s1", [
      createTextBox("title", createFrame(0, 0, 1000, 200), createTextBody([createParagraph([createTextRun("Hello world")])])),
      createShape("a", "rect", createFrame(0, 300, 100, 100)),
      createShape("b", "ellipse", createFrame(500, 400, 100, 100)),
      createGroup("g", [createShape("g1", "rect", createFrame(50, 600, 10, 10)), createShape("g2", "rect", createFrame(80, 650, 10, 10))]),
    ]),
    createSlide("s2"),
  );
  return deck;
}

const text = (editor: Editor, id = "title") => {
  const el = locateElement(editor.deck, id)!.element as ShapeElement;
  return el.text!.paragraphs.map((p) => p.inlines.map((i) => (i.type === "text" ? i.text : "\n")).join("")).join("¶");
};

const frameOf = (editor: Editor, id: string) => (locateElement(editor.deck, id)!.element as ShapeElement).frame;

describe("Editor.transact", () => {
  it("applies operations atomically and bumps the version", () => {
    const editor = new Editor(sampleDeck());
    const listener = vi.fn();
    editor.subscribe(listener);
    const r = editor.transact({
      operations: [...moveBy(editor.deck, ["a"], 10, 0), ...insertText(editor.deck, { elementId: "title" }, 5, ",")],
    });
    expect(r.ok).toBe(true);
    expect(editor.version).toBe(1);
    expect(frameOf(editor, "a").x).toBe(10);
    expect(text(editor)).toBe("Hello, world");
    expect(listener).toHaveBeenCalledWith(
      expect.objectContaining({ version: 1, kind: "transact", changes: expect.objectContaining({ slides: ["s1"] }) }),
    );
  });

  it("rejects the whole transaction when one operation fails", () => {
    const editor = new Editor(sampleDeck());
    const before = editor.deck;
    const r = editor.transact({ operations: [...moveBy(editor.deck, ["a"], 10, 0), { type: "deleteElement", elementId: "nope" }] });
    expect(r).toEqual({ ok: false, errors: [expect.objectContaining({ code: "not-found", path: ["operations", 1] })] });
    expect(editor.deck).toBe(before);
    expect(editor.version).toBe(0);
  });

  it("rejects results that fail validation (e.g. an empty group)", () => {
    const editor = new Editor(sampleDeck());
    const r = editor.transact({
      operations: [
        { type: "deleteElement", elementId: "g1" },
        { type: "deleteElement", elementId: "g2" },
      ],
    });
    expect(r).toMatchObject({
      ok: false,
      errors: expect.arrayContaining([expect.objectContaining({ code: "schema", path: ["slides", 0, "elements", 3] })]),
    });
    expect(locateElement(editor.deck, "g1")).toBeDefined();
  });

  it("rejects props that do not apply to the element type", () => {
    const editor = new Editor(sampleDeck());
    const r = editor.transact({ operations: [{ type: "setElementProps", elementId: "g", props: { fill: { kind: "none" } } }] });
    expect(r).toMatchObject({ ok: false, errors: [{ code: "invalid-prop" }] });
  });

  it("prevents moving a group into itself", () => {
    const editor = new Editor(sampleDeck());
    const r = editor.transact({ operations: [{ type: "moveElement", elementId: "g", slideId: "s1", parentId: "g", index: 0 }] });
    expect(r).toEqual({ ok: false, errors: [expect.objectContaining({ code: "cycle" })] });
  });
});

describe("undo / redo", () => {
  it("undoes and redoes a transaction", () => {
    const editor = new Editor(sampleDeck());
    const initial = editor.deck;
    editor.transact({ operations: deleteText(editor.deck, { elementId: "title" }, 0, 6) });
    const changed = editor.deck;
    editor.undo();
    expect(editor.deck).toEqual(initial);
    editor.redo();
    expect(editor.deck).toEqual(changed);
    expect(editor.version).toBe(3);
  });

  it("merges consecutive transactions with the same mergeKey into one undo step", () => {
    const editor = new Editor(sampleDeck());
    for (const [i, ch] of [..."abc"].entries()) {
      editor.transact({ operations: insertText(editor.deck, { elementId: "title" }, 11 + i, ch), mergeKey: "typing:title" });
    }
    editor.transact({ operations: moveBy(editor.deck, ["a"], 1, 1) });
    expect(text(editor)).toBe("Hello worldabc");
    editor.undo(); // 移動
    editor.undo(); // 入力3文字
    expect(text(editor)).toBe("Hello world");
    expect(editor.canUndo).toBe(false);
  });

  it("tells subscribers which version an undo, a redo or a host brings back", () => {
    const editor = new Editor(sampleDeck(), { initialVersion: 10 });
    const seen: (number | undefined)[] = [];
    editor.subscribe((event) => seen.push(event.restores));
    const insert = (at: number, mergeKey?: string) =>
      editor.transact({ operations: insertText(editor.deck, { elementId: "title" }, at, "a"), ...(mergeKey ? { mergeKey } : {}) });
    insert(0);
    insert(1, "typing");
    insert(2, "typing");
    expect([editor.version, ...seen]).toEqual([13, undefined, undefined, undefined]);
    seen.length = 0;
    editor.undo();
    editor.undo();
    editor.redo();
    editor.redo();
    editor.transact({ operations: insertText(editor.deck, { elementId: "title" }, 0, "a"), restores: 12 });
    expect(seen).toEqual([11, 10, 11, 13, 12]);
    // A version from before the first one is too old, as one that the log no longer has.
    expect(editor.propose({ baseVersion: 0, operations: insertText(editor.deck, { elementId: "title" }, 0, "a") }).errors).toMatchObject([
      { code: "base-too-old" },
    ]);
  });

  it("names the proposal of a commit to subscribers, also of one that is rebased first", () => {
    const editor = new Editor(sampleDeck());
    const seen: (Proposal | undefined)[] = [];
    editor.subscribe((event) => seen.push(event.proposal));
    const move = (x: number) => editor.propose({ baseVersion: editor.version, operations: moveBy(editor.deck, ["a"], x, 0) });
    const [first, equal] = [move(1), move(1)];
    editor.transact({ operations: moveBy(editor.deck, ["b"], 1, 0) });
    expect(editor.accept(equal).ok).toBe(true);
    editor.undo();
    expect(editor.accept(first).ok).toBe(true);
    expect(seen.map((proposal) => [proposal === equal, proposal === first])).toEqual([
      [false, false],
      [true, false],
      [false, false],
      [false, true],
    ]);
  });

  it("reports the mergeKey of a transaction to subscribers, with or without history", () => {
    // A host that mirrors the document, such as the VS Code view, keeps no history and merges the steps of its own.
    for (const historyLimit of [100, 0]) {
      const editor = new Editor(sampleDeck(), { historyLimit });
      const events: ChangeEvent[] = [];
      editor.subscribe((event) => events.push(event));
      editor.transact({ operations: insertText(editor.deck, { elementId: "title" }, 11, "a"), mergeKey: "typing:title" });
      editor.transact({ operations: insertText(editor.deck, { elementId: "title" }, 12, "b"), mergeKey: "typing:title" });
      editor.transact({ operations: moveBy(editor.deck, ["a"], 1, 1) });
      editor.transact({ operations: insertText(editor.deck, { elementId: "title" }, 13, "c"), mergeKey: "" });
      if (historyLimit) editor.undo();
      expect(events.map((event) => [event.kind, event.mergeKey])).toEqual([
        ["transact", "typing:title"],
        ["transact", "typing:title"],
        ["transact", undefined],
        ["transact", undefined],
        ...(historyLimit ? [["undo", undefined]] : []),
      ]);
      expect(events.some((event) => event.mergeKey === undefined && "mergeKey" in event)).toBe(false);
    }
  });

  it("takes back all the edits of an operation that the person gives up, and leaves nothing to redo", () => {
    const editor = new Editor(sampleDeck());
    editor.transact({ operations: moveBy(editor.deck, ["b"], 5, 0) });
    const before = editor.deck;
    const events: ChangeEvent[] = [];
    editor.subscribe((event) => events.push(event));
    const drag = () => editor.transact({ operations: moveBy(editor.deck, ["a"], 10, 0), mergeKey: "drag" });
    drag();
    drag();
    expect(editor.cancel("another")).toBeNull();
    expect(editor.cancel("drag")?.ok).toBe(true);
    expect(editor.deck).toEqual(before);
    expect([editor.canUndo, editor.canRedo]).toEqual([true, false]);
    // A host with an undo history of its own learns which version is back, and that the change belongs to the same step.
    expect(events.at(-1)).toMatchObject({ kind: "undo", restores: 1, mergeKey: "drag" });
    expect(editor.cancel("drag")).toBeNull();
    // The next drag is a step of its own.
    drag();
    editor.undo();
    expect(editor.deck).toEqual(before);
  });

  it("takes back the edits of an operation without an undo history too, as in the view of a host that has its own", () => {
    const editor = new Editor(sampleDeck(), { historyLimit: 0 });
    const before = editor.deck;
    for (let i = 0; i < 2; i++) editor.transact({ operations: moveBy(editor.deck, ["a"], 10, 0), mergeKey: "drag" });
    expect(editor.cancel("drag")?.ok).toBe(true);
    expect([editor.deck, editor.canUndo]).toEqual([before, false]);
    expect(editor.cancel("drag")).toBeNull();
  });

  it("keeps the edits of an operation when others changed the document since", () => {
    const editor = new Editor(sampleDeck());
    editor.transact({ operations: moveBy(editor.deck, ["a"], 10, 0), mergeKey: "drag" });
    editor.transact({ operations: moveBy(editor.deck, ["b"], 1, 0), origin: "external" });
    const after = editor.deck;
    expect(editor.cancel("drag")).toBeNull();
    expect(editor.deck).toBe(after);
  });

  it("clears redo after a new transaction", () => {
    const editor = new Editor(sampleDeck());
    editor.transact({ operations: moveBy(editor.deck, ["a"], 1, 0) });
    editor.undo();
    editor.transact({ operations: moveBy(editor.deck, ["b"], 1, 0) });
    expect(editor.canRedo).toBe(false);
  });
});

describe("proposals", () => {
  it("rebases a stale text edit over concurrent edits to other elements", () => {
    const editor = new Editor(sampleDeck());
    const base = editor.version;
    // The model reads "Hello world" and proposes to replace "world" with "there".
    const proposal = [
      ...deleteText(editor.deck, { elementId: "title" }, 6, 11),
      ...insertText(editor.deck, { elementId: "title" }, 6, "there"),
    ];
    // Meanwhile the user moved another shape.
    editor.transact({ operations: moveBy(editor.deck, ["a"], 1, 0) });
    const p = editor.propose({ baseVersion: base, operations: proposal, origin: "llm" });
    expect(p.conflicts).toEqual([]);
    expect(editor.accept(p).ok).toBe(true);
    expect(text(editor)).toBe("Hello there");
    // One undo reverts the accepted proposal.
    editor.undo();
    expect(text(editor)).toBe("Hello world");
  });

  it("conflicts on a stale text edit when the user edited the same text", () => {
    const editor = new Editor(sampleDeck());
    const proposal = [
      ...deleteText(editor.deck, { elementId: "title" }, 6, 11),
      ...insertText(editor.deck, { elementId: "title" }, 6, "there"),
    ];
    editor.transact({ operations: insertText(editor.deck, { elementId: "title" }, 0, ">> ") });
    const p = editor.propose({ baseVersion: 0, operations: proposal, origin: "llm" });
    expect(p.conflicts.map((c) => [c.code, c.target])).toEqual([["concurrent-edit", "element:title"]]);
  });

  it("previews without changing the document", () => {
    const editor = new Editor(sampleDeck());
    const before = editor.deck;
    const p = editor.propose({ baseVersion: 0, operations: moveBy(editor.deck, ["a"], 5, 5) });
    expect(p.preview && (locateElement(p.preview, "a")!.element as ShapeElement).frame.x).toBe(5);
    expect(p.changes.elements).toEqual(["a"]);
    expect(editor.deck).toBe(before);
  });

  it.each<[string, (d: Deck) => Operation[], (d: Deck) => Operation[], string]>([
    ["deleted target", (d) => moveBy(d, ["a"], 1, 0), () => [{ type: "deleteElement", elementId: "a" }], "target-deleted"],
    ["element inside a deleted slide", (d) => moveBy(d, ["g1"], 1, 0), () => [{ type: "deleteSlide", slideId: "s1" }], "target-deleted"],
    ["same property", (d) => moveBy(d, ["a"], 1, 0), (d) => moveBy(d, ["a"], 0, 1), "concurrent-edit"],
    [
      "overlapping text",
      (d) => deleteText(d, { elementId: "title" }, 0, 5),
      (d) => insertText(d, { elementId: "title" }, 2, "X"),
      "concurrent-edit",
    ],
    [
      "paragraph props vs text replace",
      () => [{ type: "setParagraphProps", elementId: "title", index: 0, props: { align: "center" } }],
      (d) => insertText(d, { elementId: "title" }, 0, "X"),
      "concurrent-edit",
    ],
  ])("reports a conflict for %s", (_, proposalOps, concurrentOps, code) => {
    const editor = new Editor(sampleDeck());
    const proposal = proposalOps(editor.deck);
    editor.transact({ operations: concurrentOps(editor.deck) });
    const p = editor.propose({ baseVersion: 0, operations: proposal });
    expect(p.operations).toBeNull();
    expect(p.conflicts.map((c) => c.code)).toContain(code);
    expect(editor.accept(p)).toMatchObject({ ok: false, errors: [{ code }] });
  });

  it("conflicts on different properties of the same element", () => {
    const editor = new Editor(sampleDeck());
    const proposal: Operation[] = [{ type: "setElementProps", elementId: "a", props: { fill: { kind: "none" } } }];
    editor.transact({ operations: moveBy(editor.deck, ["a"], 1, 0) });
    expect(editor.accept(editor.propose({ baseVersion: 0, operations: proposal }))).toMatchObject({
      ok: false,
      errors: [{ code: "concurrent-edit" }],
    });
  });

  it("re-rebases on accept when the document changed after propose", () => {
    const editor = new Editor(sampleDeck());
    const p = editor.propose({ baseVersion: 0, operations: insertText(editor.deck, { elementId: "title" }, 11, "!") });
    editor.transact({ operations: moveBy(editor.deck, ["a"], 1, 0) });
    expect(editor.accept(p).ok).toBe(true);
    expect(text(editor)).toBe("Hello world!");
    expect((locateElement(editor.deck, "a")!.element as ShapeElement).frame.x).toBe(1);
  });

  it("rejects proposals based on unknown versions", () => {
    const editor = new Editor(sampleDeck(), { logLimit: 2 });
    for (let i = 0; i < 4; i++) editor.transact({ operations: moveBy(editor.deck, ["a"], 1, 0) });
    expect(editor.propose({ baseVersion: 0, operations: [] }).errors[0]!.code).toBe("base-too-old");
    expect(editor.propose({ baseVersion: 99, operations: [] }).errors[0]!.code).toBe("base-too-old");
  });
});

describe("layout commands", () => {
  it("aligns visual bounds, moving group children", () => {
    const editor = new Editor(sampleDeck());
    editor.transact({ operations: align(editor.deck, ["a", "b", "g"], "right") });
    const rights = ["a", "b", "g"].map((id) => {
      const b = visualBounds(locateElement(editor.deck, id)!.element);
      return b.x + b.cx;
    });
    expect(new Set(rights).size).toBe(1);
  });

  it("distributes with equal gaps", () => {
    const deck = createEmptyDeck();
    deck.slides.push(
      createSlide(
        "s",
        [0, 100, 700].map((x, i) => createShape(`r${i}`, "rect", createFrame(x, 0, 50, 50))),
      ),
    );
    const editor = new Editor(deck);
    editor.transact({ operations: distribute(editor.deck, ["r0", "r1", "r2"], "horizontal") });
    expect(["r0", "r1", "r2"].map((id) => frameOf(editor, id).x)).toEqual([0, 350, 700]);
  });
});

// ---------------------------------------------------------------------------
// ランダムな操作列を適用し、すべて取り消すと元に戻り、すべてやり直すと同じ結果になることを確かめる。

function rng(seed: number) {
  return () => {
    seed = (seed * 1664525 + 1013904223) >>> 0;
    return seed / 2 ** 32;
  };
}

function randomOperations(deck: Deck, rand: () => number, n: number): Operation[] {
  const pick = <T>(xs: T[]): T => xs[Math.floor(rand() * xs.length)]!;
  const int = (max: number) => Math.floor(rand() * (max + 1));
  const shapes = deck.slides.flatMap((s) => s.elements).filter((e): e is ShapeElement => e.type === "shape");
  const texts = shapes.filter((s) => s.text && !s.pageNumber);
  const ops: Operation[] = [];
  for (let i = 0; i < n; i++) {
    const kind = int(15);
    if (kind === 15) return [{ type: "setSlideProps", slideId: pick(deck.slides).id, props: { hidden: pick([true, false, null]) } }];
    if (kind === 14) return [{ type: "setDeckProps", props: { strictFirstAndLastChars: pick([true, false, null]) } }];
    if (kind === 13 && shapes.length)
      return [
        {
          type: "setElementProps",
          elementId: pick(shapes).id,
          props: {
            shadow:
              rand() < 0.3
                ? null
                : {
                    color: { kind: "theme", value: "accent1", alpha: 50000 },
                    blurRadius: int(300000),
                    distance: int(200000),
                    angle: int(21599999),
                    rotateWithShape: rand() < 0.5,
                  },
          },
        },
      ];
    if (kind === 12 && texts.length)
      return [
        {
          type: "setParagraphProps",
          elementId: pick(texts).id,
          index: 0,
          props: pick([
            { latinLineBreak: pick([true, false, null]) },
            { fontAlign: pick(["top", "middle", "baseline", "bottom", null] as const) },
          ]),
        },
      ];
    if (kind === 11 && texts.length)
      return [{ type: "setTextBodyProps", elementId: pick(texts).id, props: { paragraphSpacingAtEdges: pick([true, false, null]) } }];
    if (kind === 10 && shapes.length)
      return [
        {
          type: "setElementProps",
          elementId: pick(shapes).id,
          props: {
            fill: {
              kind: "gradient",
              angle: int(21599999),
              scaled: rand() < 0.5,
              tileRect: { left: -int(100000), top: -int(100000), right: -int(100000), bottom: -int(100000) },
              flip: pick(["none", "x", "y", "xy"] as const),
              rotWithShape: rand() < 0.5,
              stops: [
                { position: 0, color: { kind: "theme", value: "accent1", alpha: int(100000) } },
                { position: int(100000), color: { kind: "rgb", value: "FF8800" } },
                { position: 100000, color: { kind: "theme", value: "accent2" } },
              ],
            },
          },
        },
      ];
    if (kind === 8) return setPageNumbering(deck, { enabled: rand() < 0.8, start: int(10), hideFirst: rand() < 0.5 });
    if (kind === 9) return setSlideNumberVisibility(deck, pick(deck.slides).id, rand() < 0.5);
    if (kind <= 2 && texts.length) {
      const el = pick(texts);
      const len = textLength(el.text!);
      const from = int(len);
      const to = from + int(len - from);
      if (kind === 0) ops.push(...insertText(deck, { elementId: el.id }, from, pick(["x", "あい", "\n", "a\nb"])));
      if (kind === 1) ops.push(...deleteText(deck, { elementId: el.id }, from, to));
      if (kind === 2)
        ops.push({
          type: "formatText",
          elementId: el.id,
          from,
          to,
          style: { bold: rand() < 0.5, size: pick([1200, 2400]), kerning: pick([0, 1200, 2400]) },
        });
    } else if (kind === 3 && shapes.length) {
      ops.push(...moveBy(deck, [pick(shapes).id], int(1000) - 500, int(1000) - 500));
    } else if (kind === 4) {
      const id = `new${Math.floor(rand() * 1e9)}`;
      ops.push({
        type: "insertElement",
        slideId: pick(deck.slides).id,
        parentId: null,
        index: int(5),
        element: createShape(id, "ellipse", createFrame(int(1000), int(1000), 100, 100)),
      });
    } else if (kind === 5 && shapes.length > 1) {
      ops.push({ type: "deleteElement", elementId: pick(shapes).id });
    } else if (kind === 6) {
      ops.push({ type: "moveSlide", slideId: pick(deck.slides).id, index: int(deck.slides.length) });
    } else if (texts.length) {
      ops.push({
        type: "setParagraphProps",
        elementId: pick(texts).id,
        index: 0,
        props: { align: pick(["left", "center", "right"] as const) },
      });
    }
    // 各操作は前の操作を適用した後のドキュメントに対して作る必要があるため、1つずつ返す。
    if (ops.length) break;
  }
  return ops;
}

describe("undo/redo property", () => {
  it.each([1, 2, 3, 4, 5, 6, 7, 8])("restores the document exactly (seed %i)", (seed) => {
    const rand = rng(seed);
    const deck = sampleDeck();
    (deck.slides[1]!.elements as ShapeElement[]).push(
      createTextBox(
        "t2",
        createFrame(0, 0, 100, 100),
        createTextBody([createParagraph([createTextRun("日本語"), createTextRun("text", { italic: true })])]),
      ),
    );
    const editor = new Editor(deck);
    const initial = editor.deck;
    // ホストへの同期と同じくJSONを経た操作列でも、同じ文書に至ることを確かめる。
    const replica = { deck: JSON.parse(JSON.stringify(initial)) as Deck };
    editor.subscribe((event) => {
      for (const op of JSON.parse(JSON.stringify(event.operations)) as Operation[]) replica.deck = applyOperation(replica.deck, op).deck;
    });
    let committed = 0;
    for (let i = 0; i < 80; i++) {
      const ops = randomOperations(editor.deck, rand, 1);
      if (editor.transact({ operations: ops }).ok) committed++;
      // 変わったスライドだけの検証が、文書全体の検証で見つかる問題を見逃さない。
      expect(validateDeck(editor.deck).filter((d) => d.severity === "error")).toEqual([]);
    }
    expect(committed).toBeGreaterThan(40);
    const final = editor.deck;
    while (editor.canUndo) editor.undo();
    expect(editor.deck).toEqual(initial);
    while (editor.canRedo) editor.redo();
    expect(editor.deck).toEqual(final);
    expect(JSON.stringify(replica.deck)).toBe(JSON.stringify(editor.deck));
  });
});

// ---------------------------------------------------------------------------
// レビューで指摘された問題（グループの回転軸、保守的な競合、操作の検証、通知の順序）の再現テスト。

function deckOf(...elements: SlideElement[]): Deck {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s1", elements));
  return deck;
}

/** グループの回転を適用した後の、子の中心のスライド上の位置。 */
function childCenter(deck: Deck, groupId: string, childId: string) {
  const gf = (locateElement(deck, groupId)!.element as GroupElement).frame;
  const c = (locateElement(deck, childId)!.element as ShapeElement).frame;
  const p = { x: gf.x + gf.cx / 2, y: gf.y + gf.cy / 2 };
  const rad = (gf.rot / 60000) * (Math.PI / 180);
  const dx = c.x + c.cx / 2 - p.x;
  const dy = c.y + c.cy / 2 - p.y;
  return { x: Math.round(p.x + dx * Math.cos(rad) - dy * Math.sin(rad)), y: Math.round(p.y + dx * Math.sin(rad) + dy * Math.cos(rad)) };
}

describe("1. group rotation center", () => {
  it("aligns the remaining visible child and restores the group with undo", () => {
    const group = createGroup("g", [
      createShape("a", "rect", createFrame(0, 0, 100, 100)),
      createShape("b", "rect", createFrame(400, 0, 100, 100)),
    ]);
    const editor = new Editor(deckOf(group));
    expect(editor.transact({ operations: [{ type: "deleteElement", elementId: "b" }] }).ok).toBe(true);
    const before = editor.deck;
    expect(editor.transact({ operations: align(editor.deck, ["g"], "right", { x: 0, y: 0, cx: 1000, cy: 1000 }) }).ok).toBe(true);
    expect(frameOf(editor, "a").x + frameOf(editor, "a").cx).toBe(1000);
    expect(editor.undo()?.ok).toBe(true);
    expect(editor.deck).toEqual(before);
    expect(editor.redo()?.ok).toBe(true);
    expect(frameOf(editor, "a").x + frameOf(editor, "a").cx).toBe(1000);
  });

  it("distributes groups using the current children's bounds", () => {
    const group = createGroup("g", [createShape("a", "rect", createFrame(300, 0, 100, 100))], {
      frame: createFrame(300, 0, 500, 100),
    });
    const editor = new Editor(
      deckOf(createShape("left", "rect", createFrame(0, 0, 100, 100)), group, createShape("right", "rect", createFrame(1000, 0, 100, 100))),
    );
    expect(editor.transact({ operations: distribute(editor.deck, ["left", "g", "right"], "horizontal") }).ok).toBe(true);
    expect(frameOf(editor, "a").x).toBe(500);
    expect(frameOf(editor, "left").x).toBe(0);
    expect(frameOf(editor, "right").x).toBe(1000);
  });

  it("keeps the other children in place when a child of a rotated group is deleted", () => {
    const group = createGroup(
      "g",
      [createShape("a", "rect", createFrame(0, 0, 100, 100)), createShape("b", "rect", createFrame(400, 0, 100, 100))],
      {
        rot: degrees(90),
      },
    );
    const editor = new Editor(deckOf(group));
    const before = childCenter(editor.deck, "g", "a");
    expect(editor.transact({ operations: [{ type: "deleteElement", elementId: "b" }] }).ok).toBe(true);
    expect(childCenter(editor.deck, "g", "a")).toEqual(before);
  });
});

describe("2. conservative conflicts", () => {
  const text = () => createTextBox("t", createFrame(0, 0, 1000, 500), createTextBody([createParagraph([createTextRun("Hello")])]));

  it("conflicts when the same characters get the same style property", () => {
    const editor = new Editor(deckOf(text()));
    const blue: Operation = { type: "formatText", elementId: "t", from: 0, to: 5, style: { color: { kind: "rgb", value: "0000FF" } } };
    editor.transact({
      operations: [{ type: "formatText", elementId: "t", from: 0, to: 5, style: { color: { kind: "rgb", value: "FF0000" } } }],
    });
    const p = editor.propose({ baseVersion: 0, operations: [blue] });
    expect(p.conflicts.map((c) => c.code)).toContain("concurrent-edit");
  });

  it("conflicts on formatting of the same text, even with different style properties", () => {
    const editor = new Editor(deckOf(text()));
    editor.transact({ operations: [{ type: "formatText", elementId: "t", from: 0, to: 5, style: { bold: true } }] });
    const p = editor.propose({
      baseVersion: 0,
      operations: [{ type: "formatText", elementId: "t", from: 0, to: 5, style: { italic: true } }],
    });
    expect(p.conflicts.map((c) => c.code)).toEqual(["concurrent-edit"]);
  });

  it("conflicts when a stale whole-text replacement would undo a text body change", () => {
    const editor = new Editor(deckOf(text()));
    const stale = (editor.deck.slides[0]!.elements[0] as ShapeElement).text!;
    editor.transact({ operations: [{ type: "setTextBodyProps", elementId: "t", props: { anchor: "bottom" } }] });
    const p = editor.propose({ baseVersion: 0, operations: [{ type: "setElementProps", elementId: "t", props: { text: stale } }] });
    expect(p.conflicts.map((c) => c.code)).toContain("concurrent-edit");
  });

  it("conflicts when a proposal deletes an element the user just edited", () => {
    const editor = new Editor(deckOf(text()));
    editor.transact({ operations: [{ type: "setElementProps", elementId: "t", props: { name: "edited" } }] });
    const p = editor.propose({ baseVersion: 0, operations: [{ type: "deleteElement", elementId: "t" }] });
    expect(p.conflicts.map((c) => c.code)).toContain("concurrent-edit");
  });

  it.each<[string, Operation[], Operation]>([
    ["edits an element in a slide", moveBy(sampleDeck(), ["a"], 1, 0), { type: "deleteSlide", slideId: "s1" }],
    ["edits a nested element in a slide", moveBy(sampleDeck(), ["g1"], 1, 0), { type: "deleteSlide", slideId: "s1" }],
    [
      "adds an element to a slide",
      [{ type: "insertElement", slideId: "s2", parentId: null, index: 0, element: createShape("new", "rect", createFrame(0, 0, 1, 1)) }],
      { type: "deleteSlide", slideId: "s2" },
    ],
    [
      "moves an element into a slide",
      [{ type: "moveElement", elementId: "a", slideId: "s2", parentId: null, index: 0 }],
      { type: "deleteSlide", slideId: "s2" },
    ],
    ["edits a child of a group", moveBy(sampleDeck(), ["g1"], 1, 0), { type: "deleteElement", elementId: "g" }],
  ])("conflicts when the user %s that the proposal deletes", (_, concurrent, deletion) => {
    const editor = new Editor(sampleDeck());
    expect(editor.transact({ operations: concurrent }).ok).toBe(true);
    const p = editor.propose({ baseVersion: 0, operations: [deletion] });
    expect(p.conflicts.map((c) => c.code)).toContain("concurrent-edit");
  });

  it("does not conflict when the proposal deletes a slide the user did not touch", () => {
    const editor = new Editor(sampleDeck());
    editor.transact({ operations: moveBy(editor.deck, ["a"], 1, 0) });
    const p = editor.propose({ baseVersion: 0, operations: [{ type: "deleteSlide", slideId: "s2" }] });
    expect(p.conflicts).toEqual([]);
  });

  it.each<Operation>([
    { type: "deleteElement", elementId: "g" },
    { type: "deleteSlide", slideId: "s1" },
  ])("rechecks descendant edits when accepting $type", (deletion) => {
    const editor = new Editor(sampleDeck());
    const p = editor.propose({ baseVersion: 0, operations: [deletion] });
    expect(p.conflicts).toEqual([]);
    expect(editor.transact({ operations: moveBy(editor.deck, ["g1"], 1, 0) }).ok).toBe(true);
    const before = editor.deck;
    const result = editor.accept(p);
    expect(result).toMatchObject({ ok: false, errors: [{ code: "concurrent-edit" }] });
    if (!result.ok) expect(result.errors.map((e) => e.code)).toContain("concurrent-edit");
    expect(editor.deck).toBe(before);
  });

  it("checks descendants after earlier moves within the proposal", () => {
    const editor = new Editor(sampleDeck());
    expect(editor.transact({ operations: [{ type: "setElementProps", elementId: "a", props: { name: "human edit" } }] }).ok).toBe(true);
    const p = editor.propose({
      baseVersion: 0,
      operations: [
        { type: "moveElement", elementId: "a", slideId: "s1", parentId: "g", index: 0 },
        { type: "deleteElement", elementId: "g" },
      ],
    });
    expect(p.conflicts).toEqual([expect.objectContaining({ index: 1, code: "concurrent-edit" })]);
    expect(editor.accept(p)).toMatchObject({ ok: false, errors: [{ code: "concurrent-edit" }] });
    expect(locateElement(editor.deck, "a")!.element.name).toBe("human edit");
  });

  it("conflicts when a proposal moves a child that the user edited out of a group before deleting the group", () => {
    const editor = new Editor(sampleDeck());
    expect(editor.transact({ operations: [{ type: "setElementProps", elementId: "g1", props: { name: "human edit" } }] }).ok).toBe(true);
    const p = editor.propose({
      baseVersion: 0,
      operations: [
        { type: "moveElement", elementId: "g1", slideId: "s1", parentId: null, index: 0 },
        { type: "deleteElement", elementId: "g" },
      ],
    });
    expect(p.conflicts.map((c) => [c.code, c.target])).toEqual([["concurrent-edit", "element:g1"]]);
  });
});

describe("3. operation validation", () => {
  it("rejects properties that the operation does not allow, keeping undo consistent", () => {
    const editor = new Editor(deckOf());
    const bad = { type: "setSlideProps", slideId: "s1", props: { id: "renamed" } } as unknown as Operation;
    const r = editor.transact({ operations: [bad] });
    expect(r).toMatchObject({ ok: false, errors: [{ code: "invalid-operation" }] });
    expect(editor.deck.slides[0]!.id).toBe("s1");
  });

  it("rejects unknown operations and malformed values with a path", () => {
    const editor = new Editor(deckOf(createShape("a", "rect", createFrame(0, 0, 1, 1))));
    const r = editor.transact({
      operations: [
        { type: "setElementProps", elementId: "a", props: { name: "ok" } },
        { type: "explode", elementId: "a" } as unknown as Operation,
      ],
    });
    expect(r).toEqual({ ok: false, errors: [expect.objectContaining({ code: "invalid-operation", path: ["operations", 1, "type"] })] });
    const p = editor.propose({
      baseVersion: 0,
      operations: [{ type: "setElementProps", elementId: "a", props: { bogus: 1 } } as unknown as Operation],
    });
    expect(p.errors).toEqual([
      expect.objectContaining({
        code: "invalid-operation",
        path: ["operations", 0, "props", "bogus"],
        message: "Unknown property: bogus",
      }),
    ]);
  });
});

describe("4. change notifications", () => {
  it("notifies after the history is committed", () => {
    const editor = new Editor(deckOf(createShape("a", "rect", createFrame(0, 0, 1, 1))));
    const seen: boolean[] = [];
    editor.subscribe(() => seen.push(editor.canUndo));
    editor.transact({ operations: [{ type: "setElementProps", elementId: "a", props: { name: "x" } }] });
    editor.undo();
    expect(seen).toEqual([true, false]);
  });

  it("reports listener errors and continues notification, undo and redo", () => {
    const onListenerError = vi.fn();
    const editor = new Editor(deckOf(createShape("a", "rect", createFrame(0, 0, 1, 1))), { onListenerError });
    const error = new Error("listener failed");
    editor.subscribe(() => {
      throw error;
    });
    const next = vi.fn();
    editor.subscribe(next);
    expect(editor.transact({ operations: [{ type: "setElementProps", elementId: "a", props: { name: "x" } }] }).ok).toBe(true);
    expect(editor.canUndo).toBe(true);
    expect(editor.undo()?.ok).toBe(true);
    expect(editor.redo()?.ok).toBe(true);
    expect(onListenerError).toHaveBeenCalledTimes(3);
    expect(next).toHaveBeenCalledTimes(3);
    expect(onListenerError).toHaveBeenLastCalledWith(error, expect.objectContaining({ kind: "redo", version: 3 }));
  });

  it("continues when the error reporter itself throws", () => {
    const log = vi.spyOn(console, "error").mockImplementation(() => {});
    try {
      const error = new Error("reporter failed");
      const editor = new Editor(deckOf(createShape("a", "rect", createFrame(0, 0, 1, 1))), {
        onListenerError: () => {
          throw error;
        },
      });
      editor.subscribe(() => {
        throw new Error("listener failed");
      });
      const next = vi.fn();
      editor.subscribe(next);
      expect(editor.transact({ operations: [{ type: "setElementProps", elementId: "a", props: { name: "x" } }] }).ok).toBe(true);
      expect(editor.undo()?.ok).toBe(true);
      expect(next).toHaveBeenCalledTimes(2);
      expect(log).toHaveBeenCalledWith(expect.any(String), error, expect.objectContaining({ kind: "undo" }));
    } finally {
      log.mockRestore();
    }
  });
});

describe("text input commands", () => {
  const box = () =>
    createTextBox(
      "t",
      createFrame(0, 0, 1000, 500),
      createTextBody([createParagraph([createTextRun("Hello", { bold: true }), createTextRun(" world")])]),
    );
  const body = (editor: Editor) => (locateElement(editor.deck, "t")!.element as ShapeElement).text!;

  it("replaces a selection with typed text in the style before the selection", () => {
    const editor = new Editor(deckOf(box()));
    expect(editor.transact({ operations: replaceTextRange(editor.deck, { elementId: "t" }, 1, 5, "i\nthere") }).ok).toBe(true);
    const [first, second] = body(editor).paragraphs;
    expect(first!.inlines.map((i) => (i.type === "text" ? [i.text, i.style.bold] : i.type))).toEqual([["Hi", true]]);
    expect(second!.inlines.map((i) => (i.type === "text" ? [i.text, i.style.bold] : i.type))).toEqual([
      ["there", true],
      [" world", false],
    ]);
    expect(replaceTextRange(editor.deck, { elementId: "t" }, 2, 2, "")).toEqual([]);
  });

  it("inserts a line break inside the paragraph", () => {
    const editor = new Editor(deckOf(box()));
    expect(editor.transact({ operations: insertLineBreak(editor.deck, { elementId: "t" }, 5, 6) }).ok).toBe(true);
    expect(body(editor).paragraphs).toHaveLength(1);
    expect(body(editor).paragraphs[0]!.inlines.map((i) => (i.type === "text" ? i.text : "<br>"))).toEqual(["Hello", "<br>", "world"]);
    expect(textLength(body(editor))).toBe(11);
  });
});

describe("表のランダム操作列のUndo/Redo", () => {
  it.each([11, 22, 33, 44, 55, 66, 77, 88])("構造と文字を完全に復元する seed %i", (seed) => {
    const rand = rng(seed);
    const int = (n: number) => Math.floor(rand() * n);
    const editor = new Editor(deckOf(createTable("table", createFrame(0, 0, 3000000, 1500000))));
    const initial = editor.deck;
    for (let i = 0; i < 80; i++) {
      const table = editor.deck.slides[0]!.elements[0] as TableElement;
      const cell = table.cells[int(table.cells.length)]!;
      const axis = rand() < 0.5 ? "row" : "column";
      const n = axis === "row" ? table.rows.map((r) => r.height).length : table.columns.map((c) => c.width).length;
      let ops: Operation[];
      // Values 0 to 11 have cases of their own, and 12 formats cell text in the default branch.
      switch (int(13)) {
        case 0:
          ops = setPlainText(editor.deck, { elementId: table.id, cellId: cell.id }, `文字${i}\n次段落`);
          break;
        case 1:
          ops = changeTableAxis(editor.deck, table.id, axis, int(n + 1), "insert", undefined, 1 + int(3));
          break;
        case 2: {
          const index = int(n);
          ops = n > 1 ? changeTableAxis(editor.deck, table.id, axis, index, "delete", undefined, 1 + int(Math.min(n - 1, n - index))) : [];
          break;
        }
        case 3:
          ops = mergeTableCells(editor.deck, table.id, {
            row: 0,
            column: 0,
            rowSpan: table.rows.map((r) => r.height).length,
            columnSpan: table.columns.map((c) => c.width).length,
          });
          break;
        case 4:
          ops = splitTableCell(editor.deck, table.id, cell.id);
          break;
        case 5:
          ops = resizeTableAxis(editor.deck, table.id, axis, int(n), 100000 + int(500000));
          break;
        case 6: {
          // The range of one cell never cuts a merged cell. Its outer edges also change the facing sides of its neighbors.
          const targets: TableBorderTarget[] = [
            "all",
            "outside",
            "inside",
            "top",
            "bottom",
            "left",
            "right",
            "insideHorizontal",
            "insideVertical",
          ];
          const borders: TableBorder[] = [
            { kind: "none" },
            { kind: "solid", color: { kind: "rgb", value: "336699" }, width: 12700 * (1 + int(4)), dash: rand() < 0.5 ? "dash" : "sysDot" },
          ];
          const range = { row: cell.row, column: cell.column, rowSpan: cell.rowSpan, columnSpan: cell.columnSpan };
          ops = setTableBorders(editor.deck, table.id, range, targets[int(targets.length)]!, borders[int(borders.length)]!);
          break;
        }
        case 7:
          ops = pasteTableTsv(editor.deck, table.id, cell.row, cell.column, `貼付${i}`);
          break;
        case 9:
          ops = distributeTableAxis(editor.deck, table.id, "column");
          break;
        case 11:
          ops = resizeTable(editor.deck, table.id, { ...table.frame, cx: 1000000 + int(4000000), cy: 1000000 + int(4000000) });
          break;
        case 10:
          ops = fitTableRows(editor.deck, table.id, Object.fromEntries(table.cells.map((c) => [c.id, 100000 + int(900000)])));
          break;
        case 8:
          ops = clearTableCells(editor.deck, table.id, {
            row: cell.row,
            column: cell.column,
            rowSpan: cell.rowSpan,
            columnSpan: cell.columnSpan,
          });
          break;
        default:
          ops = [
            { type: "formatText", elementId: table.id, cellId: cell.id, from: 0, to: textLength(cell.text), style: { bold: rand() < 0.5 } },
          ];
      }
      expect(editor.transact({ operations: ops }).ok).toBe(true);
    }
    const final = editor.deck;
    while (editor.canUndo) expect(editor.undo()?.ok).toBe(true);
    expect(editor.deck).toEqual(initial);
    while (editor.canRedo) expect(editor.redo()?.ok).toBe(true);
    expect(editor.deck).toEqual(final);
  });
});

describe("追加操作の導出", () => {
  it("提案に反映し、文字と寸法を同時にUndo/Redoする", () => {
    const deck = createEmptyDeck();
    deck.slides.push(createSlide("s", [createTable("t", createFrame(0, 0, 3000000, 3000000))]));
    const derive = vi.fn((next: Deck) => {
      const table = next.slides[0]!.elements[0] as import("./schema.ts").TableElement;
      if (!table.cells[0]!.text.paragraphs[0]!.inlines.length || table.rows.map((r) => r.height)[0] === 2000000) return [];
      return resizeTableAxis(next, "t", "row", 0, 2000000);
    });
    const editor = new Editor(deck, { deriveOperations: derive });
    const before = editor.deck;
    const proposal = editor.propose({ baseVersion: 0, operations: setPlainText(deck, { elementId: "t", cellId: "t.r0c0" }, "文字") });
    expect(proposal.errors).toEqual([]);
    expect((proposal.preview!.slides[0]!.elements[0] as import("./schema.ts").TableElement).rows.map((r) => r.height)[0]).toBe(2000000);
    expect(editor.accept(proposal).ok).toBe(true);
    const after = editor.deck;
    derive.mockClear();
    expect(editor.undo()?.ok).toBe(true);
    expect(editor.deck).toEqual(before);
    expect(editor.redo()?.ok).toBe(true);
    expect(editor.deck).toEqual(after);
    expect(derive).not.toHaveBeenCalled();
  });
  it("追加操作の失敗時は文書も履歴も変えない", () => {
    const deck = createEmptyDeck();
    const editor = new Editor(deck, { deriveOperations: () => [{ type: "deleteSlide", slideId: "missing" }] });
    const before = editor.deck;
    expect(editor.transact({ operations: [{ type: "insertSlide", index: 0, slide: createSlide("s") }] })).toMatchObject({
      ok: false,
      errors: [{ code: "not-found" }],
    });
    expect(editor.deck).toBe(before);
    expect(editor.version).toBe(0);
    expect(editor.canUndo).toBe(false);
  });
});

it("複製・回転・寸法・重なり順を混ぜても全Undo/Redoで一致する", () => {
  for (let seed = 1; seed <= 8; seed++) {
    const editor = new Editor(deckOf(createShape("shape", "rect", createFrame(0, 0, 3000000, 2000000))));
    const before = editor.deck;
    let random = seed;
    for (let i = 0; i < 30; i++) {
      random = (Math.imul(random, 1664525) + 1013904223) >>> 0;
      const slide = editor.deck.slides[0]!,
        shape = slide.elements[random % slide.elements.length]! as ShapeElement;
      const ops =
        i % 5 === 0 && slide.elements.length < 15
          ? duplicateElements(editor.deck, [shape.id])
          : i % 5 === 1
            ? rotateElement(editor.deck, shape.id, random % 21600000)
            : i % 5 === 2
              ? resizeShape(shape, "se", 10000, 20000)
              : i % 5 === 3 && editor.deck.slides.length < 5
                ? duplicateSlide(editor.deck, slide.id)
                : reorderElements(editor.deck, [shape.id], "back");
      expect(editor.transact({ operations: ops }).ok).toBe(true);
    }
    const after = editor.deck;
    while (editor.canUndo) expect(editor.undo()?.ok).toBe(true);
    expect(editor.deck).toEqual(before);
    while (editor.canRedo) expect(editor.redo()?.ok).toBe(true);
    expect(editor.deck).toEqual(after);
  }
});

it("作成コマンドと表の構造変更を混ぜても全Undo/Redoで戻せる", () => {
  for (let seed = 1; seed <= 6; seed++) {
    const deck = createEmptyDeck();
    deck.assets.push({ id: "a", kind: "image", uri: "asset:a", mimeType: "image/png", pixelWidth: 600, pixelHeight: 400 });
    const editor = new Editor(deck),
      before = editor.deck;
    editor.transact({ operations: addSlide(editor.deck, "s") });
    let random = seed;
    for (let i = 0; i < 24; i++) {
      random = (Math.imul(random, 1664525) + 1013904223) >>> 0;
      const frame = createFrame(random % 100000, 0, 3000000, 2000000),
        id = `e${i}`;
      const ops =
        random % 3 === 0
          ? addTable(editor.deck, "s", id, frame, 2 + (random % 3), 3)
          : random % 3 === 1
            ? addImage(editor.deck, "s", id, "a", frame, i % 2 ? "cover" : "contain")
            : addTextBox(editor.deck, "s", id, frame, "本文\n続き");
      expect(editor.transact({ operations: ops }).ok).toBe(true);
      if (random % 3 === 0) expect(editor.transact({ operations: changeTableAxis(editor.deck, id, "row", 1, "insert") }).ok).toBe(true);
    }
    const after = editor.deck;
    while (editor.canUndo) expect(editor.undo()?.ok).toBe(true);
    expect(editor.deck).toEqual(before);
    while (editor.canRedo) expect(editor.redo()?.ok).toBe(true);
    expect(editor.deck).toEqual(after);
  }
});

it("変更通知は導出操作を含み、別のEditorに同期できる", () => {
  const deck = deckOf(createShape("s", "rect", createFrame(0, 0, 1000, 1000)));
  const source = new Editor(deck, {
    deriveOperations: () => [{ type: "setElementProps", elementId: "s", props: { description: "同期" } }],
  });
  const mirror = new Editor(deck);
  source.subscribe((event) => {
    expect(Object.isFrozen(event.operations)).toBe(true);
    expect(mirror.transact({ operations: [...event.operations] }).ok).toBe(true);
  });
  source.transact({ operations: [{ type: "setElementProps", elementId: "s", props: { name: "変更" } }] });
  expect(mirror.deck).toEqual(source.deck);
  source.undo();
  expect(mirror.deck).toEqual(source.deck);
  source.redo();
  expect(mirror.deck).toEqual(source.deck);
});

it("undoes and redoes connections, their kinds, changes of groups and copies in any order", () => {
  for (let seed = 1; seed <= 10; seed++) {
    const deck = deckOf(
      createShape("a", "rect", createFrame(0, 0, 1000000, 1000000)),
      createShape("b", "ellipse", createFrame(2000000, 0, 1000000, 1000000)),
    );
    const editor = new Editor(deck),
      before = editor.deck;
    expect(editor.transact({ operations: addConnector(editor.deck, "connector", "a", "b") }).ok).toBe(true);
    expect(
      editor.transact({
        operations: [
          {
            type: "setElementProps",
            elementId: "connector",
            props: {
              geometry: seed % 2 ? (seed > 6 ? "line" : "bentConnector3") : "curvedConnector3",
              routing: seed > 6 ? "auto" : null,
            },
          },
        ],
      }).ok,
    ).toBe(true);
    let random = seed;
    const connector = () => locateElement(editor.deck, "connector")!.element as ShapeElement;
    const steps: (() => Operation[])[] = [
      () => groupElements(editor.deck, ["a", "b", "connector"], "group"),
      () => rotateElement(editor.deck, "group", random % 21600000),
      () => setElementFrame(editor.deck, "group", { cx: 2000000 + (random % 2000000) }),
      () => ungroupElements(editor.deck, ["group"]),
      () => moveBy(editor.deck, ["a"], random % 100000, random % 200000),
      () => setConnectorKind(editor.deck, connector(), (["straight", "elbow", "curved"] as const)[random % 3]!),
      () => duplicateSlide(editor.deck, editor.deck.slides[0]!.id),
      () => moveLineEnd(editor.deck, "connector", "end", { x: random % 3000000, y: random % 2000000 }),
      () => resetConnectorRoute(connector(), editor.deck),
    ];
    for (let i = 0; i < 4 * steps.length; i++) {
      random = (Math.imul(random, 1664525) + 1013904223) >>> 0;
      const operations = steps[i % steps.length]!();
      if (operations.length) expect(editor.transact({ operations }).ok).toBe(true);
    }
    const after = editor.deck;
    while (editor.canUndo) expect(editor.undo()?.ok).toBe(true);
    expect(editor.deck).toEqual(before);
    while (editor.canRedo) expect(editor.redo()?.ok).toBe(true);
    expect(editor.deck).toEqual(after);
  }
});

it("配置制約・手動移動・再配置のランダム操作をUndo/Redoで完全に復元する", () => {
  for (let seed = 1; seed <= 8; seed++) {
    const before = sampleDeck();
    const editor = new Editor(before, {
      deriveOperations: (deck) => reflowSlide(deck, "s1", (body, width) => ({ width, height: body.paragraphs.length * 200 })),
    });
    let random = seed;
    for (let n = 0; n < 30; n++) {
      random = (Math.imul(random, 1664525) + 1013904223) >>> 0;
      const slide = editor.deck.slides[0]!;
      const op: Operation =
        random % 3 === 0
          ? {
              type: "setSlideProps",
              slideId: "s1",
              props: {
                layout: {
                  type: "rows",
                  padding: 0,
                  gap: 50,
                  children: slide.elements
                    .filter((el) => el.type === "shape")
                    .map((el) => ({ type: "element", elementId: el.id, ...(el.id === "title" ? {} : { height: 100 }) })),
                },
              },
            }
          : random % 3 === 1
            ? {
                type: "setElementProps",
                elementId: "a",
                props: { frame: { ...slide.elements.find((el) => el.id === "a")!.frame, x: random % 1000 } },
              }
            : { type: "setSlideProps", slideId: "s1", props: { layout: null } };
      expect(editor.transact({ operations: [op] }).ok).toBe(true);
      if (n % 5 === 0)
        expect(
          editor.transact({ operations: setPlainText(editor.deck, { elementId: "title" }, "本文\n".repeat(1 + (random % 4))) }).ok,
        ).toBe(true);
    }
    const after = editor.deck;
    while (editor.canUndo) editor.undo();
    expect(editor.deck).toEqual(before);
    while (editor.canRedo) editor.redo();
    expect(editor.deck).toEqual(after);
  }
});

it("既定レイアウトの変更・追加を混ぜた操作列をUndo/Redoできる", () => {
  for (let seed = 1; seed <= 4; seed++) {
    const before = createEmptyDeck(),
      editor = new Editor(before);
    editor.transact({ operations: addStandardMaster(editor.deck, "standard") });
    let random = seed;
    for (let n = 0; n < 20; n++) {
      random = (Math.imul(random, 1664525) + 1013904223) >>> 0;
      const operations =
        n % 2 === 0
          ? setDefaultMasterLayout(editor.deck, editor.deck.masterLayouts![random % 6]!.id)
          : addSlide(editor.deck, `s${n}`, random % (editor.deck.slides.length + 1));
      expect(editor.transact({ operations }).ok).toBe(true);
    }
    const after = editor.deck;
    while (editor.canUndo) expect(editor.undo()?.ok).toBe(true);
    expect(editor.deck).toEqual(before);
    while (editor.canRedo) expect(editor.redo()?.ok).toBe(true);
    expect(editor.deck).toEqual(after);
  }
});

it.each(["derive", "check"])("%sフック内の再入を握り潰しても文書・版・Undo/Redoを変更しない", (kind) => {
  let enabled = false;
  const hook = () => {
    if (enabled) {
      try {
        editor.undo();
      } catch {
        /* 利用側が例外を握り潰した場合も確定しない。 */
      }
    }
    return [];
  };
  const editor = new Editor(createEmptyDeck(), kind === "derive" ? { deriveOperations: hook } : { checkTransaction: hook });
  expect(editor.transact({ operations: addSlide(editor.deck, "one") }).ok).toBe(true);
  expect(editor.transact({ operations: addSlide(editor.deck, "two") }).ok).toBe(true);
  editor.undo();
  const before = editor.deck;
  const version = editor.version;
  enabled = true;
  expect(editor.transact({ operations: addSlide(editor.deck, "three") })).toMatchObject({
    ok: false,
    errors: [{ code: kind === "derive" ? "derived-operation" : "transaction-check" }],
  });
  expect(editor.deck).toBe(before);
  expect(editor.version).toBe(version);
  expect(editor.canUndo).toBe(true);
  expect(editor.canRedo).toBe(true);
  enabled = false;
  expect(editor.redo()?.ok).toBe(true);
  expect(editor.deck.slides.map((s) => s.id)).toEqual(["one", "two"]);
});

it("独自データと位置・削除・復元のランダム列を全Undo/Redoする", async () => {
  const { ExtensionRegistry } = await import("./extensions.ts");
  const { default: Type } = await import("typebox");
  const source = createEmptyDeck();
  source.slides.push(
    createSlide("custom-slide", [
      {
        type: "custom",
        id: "custom",
        name: "独自",
        role: "none",
        description: "",
        frame: createFrame(0, 0, 1000000, 1000000),
        extension: "test:random",
        dataVersion: 1,
        data: { value: 0 },
        references: { assets: {}, elements: {} },
      },
    ]),
  );
  const editor = new Editor(source, {
    extensions: new ExtensionRegistry({
      elements: [{ id: "test:random", version: 1, schema: Type.Object({ value: Type.Number() }, { additionalProperties: false }) }],
    }),
  });
  const initial = editor.deck;
  let seed = 12345;
  for (let i = 0; i < 80; i++) {
    seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
    const operations: Operation[] = !editor.deck.slides[0]!.elements.length
      ? [{ type: "insertElement", slideId: "custom-slide", parentId: null, index: 0, element: source.slides[0]!.elements[0]! }]
      : seed % 4 === 0
        ? [{ type: "deleteElement", elementId: "custom" }]
        : seed % 2
          ? [{ type: "setCustomData", elementId: "custom", dataVersion: 1, data: { value: seed } }]
          : moveBy(editor.deck, ["custom"], seed % 1000, seed % 300);
    expect(editor.transact({ operations }).ok).toBe(true);
  }
  const final = editor.deck;
  while (editor.canUndo) expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(initial);
  while (editor.canRedo) expect(editor.redo()?.ok).toBe(true);
  expect(editor.deck).toEqual(final);
});

it("メタデータと本文・表構造・削除復元のランダム操作列を全Undo/Redoする", () => {
  for (let seed = 1; seed <= 4; seed++) {
    const source = sampleDeck();
    source.sections = [{ id: "sec", name: "章", slideIds: ["s1", "s2"] }];
    source.slides[0]!.elements.push(createTable("t", createFrame(0, 0, 2000000, 1000000), 2, 2));
    const editor = new Editor(source);
    const initial = editor.deck;
    let random = seed;
    for (let i = 0; i < 100; i++) {
      random = (Math.imul(random, 1664525) + 1013904223) >>> 0;
      const table = locateElement(editor.deck, "t")!.element as TableElement;
      const targets: import("./operations.ts").MetadataTarget[] = [
        { kind: "deck" },
        { kind: "slide", slideId: "s1" },
        { kind: "section", sectionId: "sec" },
        { kind: "element", elementId: "title" },
        { kind: "element", elementId: "g1" },
        { kind: "element", elementId: "t" },
        { kind: "tableRow", elementId: "t", rowId: table.rows[0]!.id },
        { kind: "tableColumn", elementId: "t", columnId: table.columns[0]!.id },
        { kind: "tableCell", elementId: "t", cellId: table.cells[0]!.id },
      ];
      const choice = (random >>> 8) % 6;
      const operations: Operation[] =
        choice < 3
          ? [{ type: "setMetadata", target: targets[random % targets.length]!, metadata: choice === 0 ? null : { app: { value: random } } }]
          : choice === 3
            ? setPlainText(editor.deck, { elementId: "title" }, String(random))
            : choice === 4
              ? changeTableAxis(editor.deck, "t", "row", 0, table.rows.length > 2 ? "delete" : "insert")
              : locateElement(editor.deck, "a")
                ? [{ type: "deleteElement", elementId: "a" }]
                : [{ type: "insertElement", slideId: "s1", parentId: null, index: 1, element: source.slides[0]!.elements[1]! }];
      expect(editor.transact({ operations }).ok).toBe(true);
    }
    const final = editor.deck;
    while (editor.canUndo) expect(editor.undo()?.ok).toBe(true);
    expect(editor.deck).toEqual(initial);
    while (editor.canRedo) expect(editor.redo()?.ok).toBe(true);
    expect(editor.deck).toEqual(final);
  }
});

it("本文端余白の省略・明示false・trueを図形と表セルでUndo/Redoする", () => {
  const deck = sampleDeck();
  const table = createTable("table", createFrame(0, 0, 1000000, 1000000), 1, 1);
  deck.slides[0]!.elements.push(table);
  for (const target of [{ elementId: "title" }, { elementId: "table", cellId: table.cells[0]!.id }]) {
    const editor = new Editor(deck);
    const states = [editor.deck];
    for (const value of [true, false, null, true]) {
      expect(editor.transact({ operations: [{ type: "setTextBodyProps", ...target, props: { paragraphSpacingAtEdges: value } }] }).ok).toBe(
        true,
      );
      const body = getTextBody(editor.deck, target.elementId, target.cellId);
      expect(body.paragraphSpacingAtEdges).toBe(value ?? undefined);
      expect(Object.hasOwn(body, "paragraphSpacingAtEdges")).toBe(value !== null);
      states.push(editor.deck);
    }
    for (let i = states.length - 2; i >= 0; i--) {
      expect(editor.undo()?.ok).toBe(true);
      expect(editor.deck).toStrictEqual(states[i]);
    }
    for (let i = 1; i < states.length; i++) {
      expect(editor.redo()?.ok).toBe(true);
      expect(editor.deck).toStrictEqual(states[i]);
    }
  }
});

describe("undo and redo replay the recorded operations", () => {
  // Validation allows a connector end 1 EMU off its target's connection point, as an imported file can have. An edit on
  // the slide snaps it, and that snap is part of the edit's undo step.
  function deckWithLooseConnector() {
    const deck = createEmptyDeck();
    deck.slides.push(
      createSlide("s", [
        createShape("a", "rect", createFrame(0, 0, 1000000, 1000000)),
        createShape("b", "rect", createFrame(3000000, 0, 1000000, 1000000)),
        createLine(
          "c",
          { x: 1000000, y: 500000 },
          { x: 3000001, y: 500000 },
          { connections: { start: { elementId: "a", side: "right" }, end: { elementId: "b", side: "left" } } },
        ),
      ]),
    );
    return deck;
  }

  it("returns to the document before an edit whose built-in follow-up changed a connector", () => {
    const editor = new Editor(deckWithLooseConnector());
    const before = editor.deck;
    expect(editor.transact({ operations: [{ type: "setElementProps", elementId: "a", props: { name: "A" } }] }).ok).toBe(true);
    const after = editor.deck;
    expect(after.slides[0]!.elements[2]!.frame.cx).toBe(2000000);
    expect(editor.undo()?.ok).toBe(true);
    expect(editor.deck).toStrictEqual(before);
    expect(editor.redo()?.ok).toBe(true);
    expect(editor.deck).toStrictEqual(after);
  });
});
