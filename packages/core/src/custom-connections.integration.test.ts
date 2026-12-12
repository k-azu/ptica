// 独自要素をコネクタの接続先と自動配置の対象にできることを確かめる。
// 接続点は枠だけから決まるので、拡張の登録の有無で文書の正しさが変わらない。
import Type from "typebox";
import { describe, expect, it } from "vitest";
import { locateElement } from "./apply.ts";
import { addConnector, lineConnectionSites, lineEndpoints } from "./connectors.ts";
import type { CustomElement, Deck, ShapeElement } from "./drawing-view.ts";
import { Editor } from "./editor.ts";
import { isConnectionTarget, supportsFlowLayout } from "./element-traits.ts";
import { ExtensionRegistry } from "./extensions.ts";
import { createEmptyDeck, createFrame, createShape, createSlide } from "./factory.ts";
import { reflowSlide } from "./flow-layout.ts";
import { validateDeck } from "./validate.ts";

const card = (id: string, x: number): CustomElement => ({
  type: "custom",
  id,
  name: "独自",
  role: "none",
  description: "",
  frame: createFrame(x, 1000000, 2000000, 1000000),
  extension: "test:card",
  dataVersion: 1,
  data: {},
  references: { assets: {}, elements: {} },
});

function setup(): Deck {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [card("c", 0), createShape("r", "rect", createFrame(4000000, 1000000, 1000000, 1000000))]));
  return deck;
}

const line = (deck: Deck) => locateElement(deck, "line")!.element as ShapeElement;
const registry = () => new ExtensionRegistry({ elements: [{ id: "test:card", version: 1, schema: Type.Object({}) }] });

describe("独自要素へのコネクタ", () => {
  it("独自要素は接続先・自動配置の対象になり、線は接続先にならない", () => {
    expect(isConnectionTarget(card("c", 0))).toBe(true);
    expect(supportsFlowLayout(card("c", 0))).toBe(true);
    expect(isConnectionTarget(createShape("l", "line", createFrame(0, 0, 10, 10)))).toBe(false);
  });

  it("独自要素とつなぎ、移動に追従し、削除で接続を外し、Undoで戻す", () => {
    const editor = new Editor(setup(), { extensions: registry() });
    expect(editor.transact({ operations: addConnector(editor.deck, "line", "c", "r") }).ok).toBe(true);
    // 独自要素の枠の右辺の中点から、図形の左辺の中点へつなぐ。
    expect(lineEndpoints(line(editor.deck))).toEqual({ start: { x: 2000000, y: 1500000 }, end: { x: 4000000, y: 1500000 } });
    expect(lineConnectionSites(editor.deck, "line").filter((site) => site.elementId === "c")).toHaveLength(4);
    const moved = { ...card("c", 0).frame, x: 500000, y: 0 };
    expect(editor.transact({ operations: [{ type: "setElementProps", elementId: "c", props: { frame: moved } }] }).ok).toBe(true);
    expect(lineEndpoints(line(editor.deck)).start).toEqual({ x: 2500000, y: 500000 });
    const connected = line(editor.deck);
    expect(editor.transact({ operations: [{ type: "deleteElement", elementId: "c" }] }).ok).toBe(true);
    expect(line(editor.deck).connections).toEqual({ end: { elementId: "r", side: "left" } });
    editor.undo();
    expect(line(editor.deck)).toEqual(connected);
  });

  it("拡張が未登録の環境でも、独自要素への接続を持つ文書はそのまま正しい", () => {
    const editor = new Editor(setup(), { extensions: registry() });
    expect(editor.transact({ operations: addConnector(editor.deck, "line", "c", "r") }).ok).toBe(true);
    expect(validateDeck(editor.deck).filter((d) => d.severity === "error")).toEqual([]);
    const reopened = new Editor(JSON.parse(JSON.stringify(editor.deck)) as Deck);
    expect(line(reopened.deck).connections?.start).toEqual({ elementId: "c", side: "right" });
    // 未登録でも、独自要素を動かせば線が追従する（独自データの変更ではないため拒否しない）。
    const frame = { ...card("c", 0).frame, y: 2000000 };
    expect(reopened.transact({ operations: [{ type: "setElementProps", elementId: "c", props: { frame } }] }).ok).toBe(true);
    expect(lineEndpoints(line(reopened.deck)).start).toEqual({ x: 2000000, y: 2500000 });
  });
});

describe("独自要素の自動配置", () => {
  it("配置構造に含められ、幅は配置に合わせ、高さは枠の高さか配置で指定した高さにする", () => {
    const deck = setup();
    deck.slides[0]!.layout = {
      type: "rows",
      gap: 100000,
      padding: 200000,
      children: [
        { type: "element", elementId: "c" },
        { type: "element", elementId: "r", height: 300000 },
      ],
    };
    expect(validateDeck(deck).filter((d) => d.severity === "error")).toEqual([]);
    const editor = new Editor(deck);
    const operations = reflowSlide(editor.deck, "s");
    expect(editor.transact({ operations }).ok).toBe(true);
    const frame = (id: string) => locateElement(editor.deck, id)!.element.frame;
    const width = editor.deck.slideSize.cx - 400000;
    expect(frame("c")).toMatchObject({ x: 200000, y: 200000, cx: width, cy: 1000000 });
    expect(frame("r")).toMatchObject({ x: 200000, y: 1300000, cx: width, cy: 300000 });
  });
});
