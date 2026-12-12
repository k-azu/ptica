// 上下の辺どうしをカギ線で結ぶと、縦・横・縦の経路になり、接続先を動かしても向きを保つことを確かめる。
import { describe, expect, it } from "vitest";
import { applyOperation, locateElement } from "./apply.ts";
import { insertConnectorSegmentDetour } from "./connector-edit.ts";
import { connectorPathPoints } from "./connector-path.ts";
import { addConnector, connectionOperations, lineConnectionSites, lineEndpoints, moveLineEnd } from "./connectors.ts";
import type { Deck, ShapeElement } from "./drawing-view.ts";
import { Editor } from "./editor.ts";
import { createEmptyDeck, createFrame, createShape, createSlide } from "./factory.ts";

function setup(): Deck {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createShape("top", "rect", createFrame(1000000, 500000, 2000000, 1000000)),
      createShape("bottom", "rect", createFrame(4000000, 3000000, 2000000, 1000000)),
    ]),
  );
  return deck;
}
const apply = (deck: Deck, ops: ReturnType<typeof addConnector>) => ops.reduce((d, op) => applyOperation(d, op).deck, deck);
const line = (deck: Deck) => locateElement(deck, "line")!.element as ShapeElement;
const rounded = (points: { x: number; y: number }[]) => points.map((p) => ({ x: Math.round(p.x), y: Math.round(p.y) }));

it("自動折れ線を手で迂回させたらその経路を保ち、自動に戻すと現在の接続辺で引き直す", () => {
  const editor = new Editor(setup());
  const run = (operations: ReturnType<typeof addConnector>) => expect(editor.transact({ operations }).ok).toBe(true);
  run(addConnector(editor.deck, "line", "top", "bottom", "auto"));
  const automatic = line(editor.deck);
  run(insertConnectorSegmentDetour(automatic, 0, { x: -300000, y: -300000 }));
  const manual = line(editor.deck);
  expect(manual.routing).toBe("elbow");
  expect(manual.connectorPath!.points.length).toBe(automatic.connectorPath!.points.length + 4);
  run([{ type: "setElementProps", elementId: "line", props: { routing: "auto" } }]);
  expect(line(editor.deck)).toEqual(automatic);
  editor.undo();
  expect(line(editor.deck)).toEqual(manual);
});

it("自動折れ線は再接続・接続先の移動に応じて折れ点の数を変え、Undo/Redoで復元する", () => {
  const editor = new Editor(setup());
  const route = () => connectorPathPoints(line(editor.deck));
  const run = (operations: ReturnType<typeof addConnector>) => expect(editor.transact({ operations }).ok).toBe(true);
  run(addConnector(editor.deck, "line", "top", "bottom", "auto", { startSide: "right", endSide: "top" }));
  expect(route()).toEqual([
    { x: 3000000, y: 1000000 },
    { x: 5000000, y: 1000000 },
    { x: 5000000, y: 3000000 },
  ]);
  const left = lineConnectionSites(editor.deck, "line").find((s) => s.elementId === "bottom" && s.side === "left")!;
  run(moveLineEnd(editor.deck, "line", "end", left));
  expect(route()).toHaveLength(4);
  const move = (x: number, y: number) =>
    run([{ type: "setElementProps", elementId: "bottom", props: { frame: createFrame(x, y, 2000000, 1000000) } }]);
  move(4000000, 500000);
  expect(route()).toEqual([
    { x: 3000000, y: 1000000 },
    { x: 4000000, y: 1000000 },
  ]);
  const aligned = editor.deck;
  move(-2000000, 500000);
  expect(route()).toHaveLength(6);
  const detour = editor.deck;
  editor.undo();
  expect(editor.deck).toEqual(aligned);
  editor.redo();
  expect(editor.deck).toEqual(detour);
  run(moveLineEnd(editor.deck, "line", "end", { x: 6000000, y: 1000000 }, null));
  expect(route()).toHaveLength(2);
  run(moveLineEnd(editor.deck, "line", "start", { x: 5000000, y: 2000000 }, null));
  expect(route()).toHaveLength(3);
  expect(line(editor.deck).connections).toBeUndefined();
});

it("回転・反転した接続先の見た目に合わせて出入りする", () => {
  const editor = new Editor(setup());
  expect(
    editor.transact({ operations: addConnector(editor.deck, "line", "top", "bottom", "auto", { startSide: "right", endSide: "left" }) }).ok,
  ).toBe(true);
  const box = locateElement(editor.deck, "top")!.element;
  expect(
    editor.transact({
      operations: [{ type: "setElementProps", elementId: "top", props: { frame: { ...box.frame, rot: 5400000, flipH: true } } }],
    }).ok,
  ).toBe(true);
  const [a, b] = connectorPathPoints(line(editor.deck));
  expect(b!.x).toBe(a!.x);
  expect(b!.y).toBeLessThan(a!.y);
});

describe("上下の辺を結ぶカギ線", () => {
  it("下辺から上辺へ縦・横・縦で結ぶ", () => {
    const deck = apply(setup(), addConnector(setup(), "line", "top", "bottom", "elbow", { startSide: "bottom", endSide: "top" }));
    const shape = line(deck);
    expect(lineEndpoints(shape)).toEqual({ start: { x: 2000000, y: 1500000 }, end: { x: 5000000, y: 3000000 } });
    expect(rounded(connectorPathPoints(shape))).toEqual([
      { x: 2000000, y: 1500000 },
      { x: 2000000, y: 2250000 },
      { x: 5000000, y: 2250000 },
      { x: 5000000, y: 3000000 },
    ]);
  });

  it("接続先を動かしても縦・横・縦を保つ", () => {
    const before = apply(setup(), addConnector(setup(), "line", "top", "bottom", "elbow", { startSide: "bottom", endSide: "top" }));
    const moved = applyOperation(before, {
      type: "setElementProps",
      elementId: "bottom",
      props: { frame: createFrame(500000, 3000000, 2000000, 1000000) },
    }).deck;
    const after = connectionOperations(before, moved, ["s"]).reduce((d, op) => applyOperation(d, op).deck, moved);
    const points = rounded(connectorPathPoints(line(after)));
    expect(points[0]).toEqual({ x: 2000000, y: 1500000 });
    expect(points.at(-1)).toEqual({ x: 1500000, y: 3000000 });
    expect(points[1]!.x).toBe(points[0]!.x);
    expect(points[2]!.x).toBe(points[3]!.x);
  });

  it("真上下に並ぶときと直線は回転しない", () => {
    const deck = setup();
    expect(
      line(apply(deck, addConnector(deck, "line", "top", "bottom", "straight", { startSide: "bottom", endSide: "top" }))).frame.rot,
    ).toBe(0);
  });
});
