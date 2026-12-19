import { describe, expect, it } from "vitest";
import { applyOperation } from "./apply.ts";
import type { Operation } from "./drawing-operations.ts";
import type { CustomElement, Deck, GroupElement } from "./drawing-view.ts";
import { Editor } from "./editor.ts";
import {
  documentIds,
  elementIds,
  elementReferences,
  elementTextBodies,
  mapElementReferences,
  mapElementTextBodies,
  ownedIds,
  supportsTransform,
} from "./element-traits.ts";
import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
} from "./factory.ts";
import { addStandardMaster } from "./masters.ts";
import { addSection } from "./sections.ts";
import { createTable } from "./table.ts";
import { validateDeck } from "./validate.ts";

const custom = (id: string): CustomElement => ({
  type: "custom",
  id,
  name: "独自",
  role: "none",
  description: "",
  frame: createFrame(0, 0, 1000, 1000),
  extension: "test:card",
  dataVersion: 1,
  data: {},
  textSlots: { title: createTextBody([createParagraph([createTextRun("見出し")])]), body: createTextBody([createParagraph([])]) },
  references: { assets: {}, elements: {} },
});

/** あらゆる種類のIDを持つ文書。 */
function sample(): Deck {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "asset", kind: "image", mimeType: "image/png", uri: "data:,", pixelWidth: 1, pixelHeight: 1 });
  deck.slides.push(
    createSlide("s1", [
      createGroup("g", [createShape("inner", "rect", createFrame(0, 0, 10, 10)), createTable("tbl", createFrame(0, 0, 2000, 2000), 2, 2)]),
      custom("c"),
    ]),
    createSlide("s2", [createTextBox("t", createFrame(0, 0, 1000, 1000), createTextBody([createParagraph([createTextRun("本文")])]))]),
  );
  let editor = new Editor(deck);
  for (const operations of [addSection(editor.deck, "sec", "本文", "s1"), addStandardMaster(editor.deck, "master")]) {
    expect(editor.transact({ operations }).ok).toBe(true);
  }
  editor = new Editor(editor.deck);
  return editor.deck;
}

describe("要素のID", () => {
  it("要素と子孫の要素IDは文書順で、表の行・列・セルは要素の持つIDにだけ含める", () => {
    const deck = sample();
    const group = deck.slides[0]!.elements[0]!;
    expect(elementIds(group)).toEqual(["g", "inner", "tbl"]);
    const table = group.type === "group" ? group.children[1]! : group;
    const parts = table.type === "table" ? [...table.rows, ...table.columns, ...table.cells].map((item) => item.id) : [];
    expect(parts).toHaveLength(8);
    expect(ownedIds(group)).toEqual(["g", "inner", "tbl", ...parts]);
  });

  it("文書全体のIDは、重複すると意味の検査で拒否されるIDとちょうど一致する", () => {
    const deck = sample();
    const ids = documentIds(deck);
    expect(ids.has("sec") && ids.has("asset") && ids.has("master") && ids.has("s2") && ids.has("t")).toBe(true);
    // 原本・レイアウトの要素も含む。
    const masterElements = [...(deck.masters ?? []), ...(deck.masterLayouts ?? [])].flatMap((s) => s.elements.map((el) => el.id));
    expect(masterElements.length).toBeGreaterThan(0);
    for (const id of masterElements) expect(ids.has(id)).toBe(true);
    // 集めたIDを新しい要素に使うと、どれも重複として拒否される。
    const insert = (id: string): Operation => ({
      type: "insertElement",
      slideId: "s2",
      parentId: null,
      index: 0,
      element: createShape(id, "rect", createFrame(0, 0, 10, 10)),
    });
    const withoutLocateGuard = (id: string) => {
      // insertElement は同じスライド群の要素IDの重複を先に弾くので、要素以外のIDは検証で確かめる。
      try {
        return validateDeck(applyOperation(deck, insert(id)).deck).some((d) => d.code === "duplicate-id");
      } catch {
        return true;
      }
    };
    for (const id of ids) expect(withoutLocateGuard(id)).toBe(true);
    // 集めていないIDは重複にならない。
    expect(withoutLocateGuard("fresh-id")).toBe(false);
  });
});

describe("要素の本文", () => {
  it("図形・表のセル・独自要素の名前付き本文を、Operation の対象と同じ形で返す", () => {
    const deck = sample();
    const [group, card] = deck.slides[0]!.elements as [
      Extract<Deck["slides"][number]["elements"][number], { type: "group" }>,
      CustomElement,
    ];
    const table = group.children[1]!;
    expect(elementTextBodies(group)).toEqual([]);
    expect(elementTextBodies(table).map(({ elementId, cellId }) => [elementId, cellId])).toEqual(
      table.type === "table" ? table.cells.map((cell) => ["tbl", cell.id]) : [],
    );
    expect(elementTextBodies(card).map(({ textSlot }) => textSlot)).toEqual(["title", "body"]);
    expect(elementTextBodies(deck.slides[1]!.elements[0]!)).toEqual([
      { elementId: "t", body: (deck.slides[1]!.elements[0] as { text: unknown }).text },
    ]);
  });

  it("本文の置き換えは、変わらなければ同じ要素を返し、変われば本文だけを差し替える", () => {
    const deck = sample();
    for (const el of [...deck.slides[0]!.elements, ...deck.slides[1]!.elements, (deck.slides[0]!.elements[0] as GroupElement).children[1]!])
      expect(mapElementTextBodies(el, (body) => body)).toBe(el);
    const card = deck.slides[0]!.elements[1]!;
    const empty = createTextBody([createParagraph([])]);
    const mapped = mapElementTextBodies(card, () => empty);
    expect(elementTextBodies(mapped).map(({ body }) => body)).toEqual([empty, empty]);
    expect({ ...mapped, textSlots: undefined }).toEqual({ ...card, textSlots: undefined });
  });
});

it("表とグラフだけは要素自体の回転・反転を持てない", () => {
  const deck = sample();
  const group = deck.slides[0]!.elements[0]!;
  expect(supportsTransform(group)).toBe(true);
  expect(supportsTransform((group as GroupElement).children[1]!)).toBe(false);
  expect(supportsTransform(deck.slides[0]!.elements[1]!)).toBe(true);
});

describe("element references", () => {
  const line = createShape("line", "line", createFrame(0, 0, 1000, 0), {
    connections: { start: { elementId: "a", side: "right" }, end: { elementId: "b", side: "left" } },
    attachedTo: { elementId: "photo", region: { x: 0, y: 0, width: 1000, height: 1000 } },
  });

  it("lists the references of an element in a fixed order, with the keys that lead to each ID", () => {
    expect(elementReferences(line)).toEqual([
      { kind: "connection", id: "a", path: ["connections", "start", "elementId"] },
      { kind: "connection", id: "b", path: ["connections", "end", "elementId"] },
      { kind: "attachment", id: "photo", path: ["attachedTo", "elementId"] },
    ]);
    const card = { ...custom("c"), references: { assets: {}, elements: { anchor: "a" } } };
    expect(elementReferences(card)).toEqual([{ kind: "customReference", id: "a", path: ["references", "elements", "anchor"] }]);
    expect(elementReferences(createShape("plain", "rect", createFrame(0, 0, 10, 10)))).toEqual([]);
  });

  it("keeps an element whose references do not change, and removes what loses every reference", () => {
    expect(mapElementReferences(line, (reference) => reference.id)).toBe(line);
    const moved = mapElementReferences(line, (reference) => (reference.id === "a" ? "a2" : reference.id));
    expect(moved).toEqual({ ...line, connections: { ...line.connections, start: { elementId: "a2", side: "right" } } });
    const detached = mapElementReferences(line, () => undefined);
    expect(detached).not.toHaveProperty("connections");
    expect(detached).not.toHaveProperty("attachedTo");
    expect({ ...detached, connections: line.connections, attachedTo: line.attachedTo }).toEqual(line);
  });
});
