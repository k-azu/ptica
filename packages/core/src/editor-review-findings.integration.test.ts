import {
  applyOperation,
  type ChangeEvent,
  type CustomElement,
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type Deck,
  Editor,
  ExtensionRegistry,
  getTextBody,
  type Operation,
  validateDeck,
} from "@ptica/core/app-api";
import { describe, expect, it, vi } from "vitest";
import * as validation from "./validate.ts";

vi.mock("./validate.ts", { spy: true });

function sample(): Deck {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createShape("a", "rect", createFrame(0, 0, 1000, 1000)),
      createTextBox("t", createFrame(0, 0, 1000, 1000), createTextBody([createParagraph([createTextRun("本文")])])),
    ]),
  );
  return deck;
}

const rename = (name: string): Operation => ({ type: "setElementProps", elementId: "a", props: { name } });

/** 通信を経たホストと同じく、操作をJSONにしてから別の文書へ適用する。 */
function replay(deck: Deck, events: readonly ChangeEvent[]): Deck {
  let replica = JSON.parse(JSON.stringify(deck)) as Deck;
  for (const event of events)
    for (const op of JSON.parse(JSON.stringify(event.operations)) as Operation[]) replica = applyOperation(replica, op).deck;
  return replica;
}

describe("省略できる項目の逆操作", () => {
  it("段落のタブ設定のUndoがJSONを通しても再現できる", () => {
    const editor = new Editor(sample());
    const before = JSON.parse(JSON.stringify(editor.deck)) as Deck;
    const events: ChangeEvent[] = [];
    editor.subscribe((event) => events.push(event));
    const tabs = [{ position: 914400, align: "left" as const }];
    expect(
      editor.transact({ operations: [{ type: "setParagraphProps", elementId: "t", index: 0, props: { tabs, defaultTabSize: 914400 } }] })
        .ok,
    ).toBe(true);
    expect(editor.undo()?.ok).toBe(true);
    expect(Object.keys(getTextBody(editor.deck, "t").paragraphs[0]!)).not.toContain("tabs");
    expect(editor.deck).toEqual(before);
    expect(replay(before, events)).toEqual(before);
    expect(editor.redo()?.ok).toBe(true);
    expect(getTextBody(editor.deck, "t").paragraphs[0]!.tabs).toEqual(tabs);
  });

  it("段落のタブ設定をnullで消せる", () => {
    const editor = new Editor(sample());
    const set = { tabs: [{ position: 914400, align: "left" as const }], defaultTabSize: 914400 };
    editor.transact({ operations: [{ type: "setParagraphProps", elementId: "t", index: 0, props: set }] });
    const result = editor.transact({
      operations: [{ type: "setParagraphProps", elementId: "t", index: 0, props: { tabs: null, defaultTabSize: null } }],
    });
    expect(result.ok).toBe(true);
    const paragraph = getTextBody(editor.deck, "t").paragraphs[0]!;
    expect("tabs" in paragraph || "defaultTabSize" in paragraph).toBe(false);
    expect(validateDeck(editor.deck).filter((d) => d.severity === "error")).toEqual([]);
    editor.undo();
    expect(getTextBody(editor.deck, "t").paragraphs[0]!.tabs).toEqual(set.tabs);
  });
});

describe("文書が変わらない変更", () => {
  it.each<[string, Operation[]]>([
    ["空の操作列", []],
    ["同じ値の設定", [rename("Shape a")]],
    ["設定して戻す操作列", [rename("x"), rename("Shape a")]],
  ])("%sは版・履歴・Redoを変えず通知もしない", (_, operations) => {
    const editor = new Editor(sample());
    editor.transact({ operations: [rename("Shape a"), { type: "setSlideProps", slideId: "s", props: { notes: "n" } }] });
    editor.undo();
    const version = editor.version;
    const deck = editor.deck;
    const listener = vi.fn();
    editor.subscribe(listener);
    const result = editor.transact({ operations });
    expect(result).toMatchObject({ ok: true, version, changes: { scope: "slides", slides: [], elements: [] } });
    expect(editor.deck).toBe(deck);
    expect(editor.canUndo).toBe(false);
    expect(editor.canRedo).toBe(true);
    expect(listener).not.toHaveBeenCalled();
  });
});

it("まとめた編集の差し引きが無くても、Undoで履歴を進められる", () => {
  const editor = new Editor(sample());
  editor.transact({ operations: [rename("x")], mergeKey: "name" });
  editor.transact({ operations: [rename("Shape a")], mergeKey: "name" });
  expect(editor.undo()?.ok).toBe(true);
  expect(editor.canUndo).toBe(false);
  expect(editor.canRedo).toBe(true);
});

it("購読者が通知の中で編集しても、全購読者へ版の順に通知する", () => {
  const editor = new Editor(sample());
  const first: number[] = [];
  const second: number[] = [];
  editor.subscribe((event) => {
    first.push(event.version);
    if (event.version === 1) expect(editor.transact({ operations: [rename("y")] }).ok).toBe(true);
  });
  editor.subscribe((event) => second.push(event.version));
  editor.transact({ operations: [rename("x")] });
  expect(first).toEqual([1, 2]);
  expect(second).toEqual([1, 2]);
});

it("導出の処理に変更前の文書を渡す", () => {
  const seen: Deck[] = [];
  const editor = new Editor(sample(), {
    deriveOperations: (_deck, _changes, previous) => {
      seen.push(previous);
      return [];
    },
  });
  const before = editor.deck;
  editor.transact({ operations: [rename("x")] });
  expect(seen).toEqual([before]);
  expect(seen[0]).toBe(before);
});

describe("Editor.create", () => {
  const custom = (dataVersion: number): CustomElement => ({
    type: "custom",
    id: "k",
    name: "",
    role: "none",
    description: "",
    frame: createFrame(0, 0, 1000, 1000),
    extension: "example",
    dataVersion,
    data: {},
    references: { elements: {}, assets: {} },
  });
  const deckWith = (element: CustomElement): Deck => {
    const deck = sample();
    deck.slides[0]!.elements.push(element);
    return deck;
  };

  it("拡張があっても分割初期化の後に全体を検証し直さない", async () => {
    const extensions = new ExtensionRegistry();
    vi.mocked(validation.validateDeck).mockClear();
    await Editor.create(deckWith(custom(0)), { extensions, yieldControl: async () => {} });
    expect(validation.validateDeck).not.toHaveBeenCalled();
  });
});
