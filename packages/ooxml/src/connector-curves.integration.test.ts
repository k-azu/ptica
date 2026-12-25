import {
  addConnector,
  type ConnectorKind,
  connectorKind,
  connectorPathPoints,
  createEmptyDeck,
  createFrame,
  createShape,
  createSlide,
  type Deck,
  Editor,
  lineEndpoints,
  moveBy,
  type ShapeElement,
  setConnectorKind,
  shapeOutline,
  validateDeck,
} from "@ptica/core/engine";
import { moveShapeAdjustment, shapeAdjustmentHandles } from "@ptica/extension-office/model";
import { strToU8, zipSync } from "fflate";
import { expect, it } from "vitest";
import { exportPptx, exportPptxParts, importPptx } from "../../../tests/fixtures/office-sdk.ts";

const SLIDE = "ppt/slides/slide1.xml";
const SIDES = ["top", "right", "bottom", "left"] as const;
const last = (deck: Deck) => deck.slides[0]!.elements.at(-1) as ShapeElement;
/** The outline in the coordinates of the slide, so that two frames for the same drawing compare as equal. */
const drawn = (shape: ShapeElement) => connectorPathPoints(shape).map(({ x, y }) => [Math.round(x), Math.round(y)]);

/** Saves as PPTX and opens it again. As saved by another program it lacks what Ptica adds for itself. */
async function reopen(deck: Deck, byAnother = false) {
  const parts = (await exportPptxParts(deck)).data;
  const xml = parts.get(SLIDE) as string;
  if (byAnother) {
    const plain = xml.replace(/<a:ext uri="[^"]*"><cx:connector [^>]*\/><\/a:ext>/g, "");
    expect(plain).not.toContain("cx:connector");
    parts.set(SLIDE, plain);
  }
  const result = importPptx(zipSync(Object.fromEntries([...parts].map(([k, v]) => [k, typeof v === "string" ? strToU8(v) : v]))));
  expect(result.diagnostics).toEqual([]);
  expect(validateDeck(result.deck)).toEqual([]);
  return { xml, deck: result.deck };
}

function joined(startSide: (typeof SIDES)[number], endSide: (typeof SIDES)[number], kind: ConnectorKind = "curved") {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createShape("a", "rect", createFrame(1000000, 1000000, 1000000, 1000000)),
      createShape("b", "rect", createFrame(4000001, 3000001, 1000000, 1000000)),
    ]),
  );
  const editor = new Editor(deck);
  expect(editor.transact({ operations: addConnector(deck, "c", "a", "b", "straight", { startSide, endSide }) }).ok).toBe(true);
  expect(editor.transact({ operations: setConnectorKind(editor.deck, last(editor.deck), kind) }).ok).toBe(true);
  return editor;
}

it.each(SIDES.flatMap((from) => SIDES.map((to) => [from, to] as const)))(
  "keeps an automatic curve from %s to %s through PPTX, which then still follows its shapes",
  async (from, to) => {
    const editor = joined(from, to);
    const curve = last(editor.deck);
    const { xml, deck } = await reopen(editor.deck);
    expect(xml).toMatch(/<p:cxnSp>.*?<a:stCxn .*?<a:endCxn .*?<a:prstGeom prst="curvedConnector[2-5]">/);
    expect(xml).not.toContain("<a:custGeom>");
    expect((await exportPptx(editor.deck)).data).toEqual((await exportPptx(editor.deck)).data);
    const restored = last(deck);
    expect(connectorKind(restored)).toBe("curved");
    expect(restored.routing).toBe("auto");
    expect(drawn(restored)).toEqual(drawn(curve));
    // The same shape moves in both documents, so both must choose the same route again.
    const again = new Editor(deck);
    for (const target of [editor, again])
      expect(target.transact({ operations: moveBy(target.deck, [target.deck.slides[0]!.elements[1]!.id], -2500000, 700000) }).ok).toBe(
        true,
      );
    expect(drawn(last(again.deck))).toEqual(drawn(last(editor.deck)));
  },
);

it("keeps the bend that a person gave a curve through PPTX, also while its shapes move", async () => {
  const editor = joined("right", "left");
  const [handle] = shapeAdjustmentHandles(last(editor.deck));
  expect(editor.transact({ operations: moveShapeAdjustment(last(editor.deck), 0, { ...handle!, x: handle!.x + 333333 }) }).ok).toBe(true);
  const bent = last(editor.deck);
  expect(bent.routing).toBeUndefined();
  const { deck } = await reopen(editor.deck);
  const restored = last(deck);
  expect(restored.routing).toBeUndefined();
  expect(connectorKind(restored)).toBe("curved");
  expect(drawn(restored)).toEqual(drawn(bent));
  const again = new Editor(deck);
  expect(again.transact({ operations: moveBy(deck, [deck.slides[0]!.elements[1]!.id], 0, 500000) }).ok).toBe(true);
  expect(connectorPathPoints(last(again.deck))[1]!.x).toBe(connectorPathPoints(bent)[1]!.x);
});

it.each(["elbow", "curved"] as const)("keeps the form of a connected line that is %s when another program saved it", async (kind) => {
  const editor = joined("right", "top", kind);
  const { deck } = await reopen(editor.deck, true);
  const restored = last(deck);
  expect(connectorKind(restored)).toBe(kind);
  expect(restored.routing).toBe("auto");
  expect(lineEndpoints(restored)).toEqual(lineEndpoints(last(editor.deck)));
  expect(drawn(restored)).toEqual(drawn(last(editor.deck)));
});

it.each(["curvedConnector2", "curvedConnector3", "curvedConnector4", "curvedConnector5"] as const)(
  "keeps a free %s and its adjustments through PPTX",
  async (geometry) => {
    const adjustments = Object.fromEntries([20000, -30000, 140000].slice(0, Number(geometry.at(-1)) - 2).map((v, i) => [`adj${i + 1}`, v]));
    const deck = createEmptyDeck();
    const frame = { ...createFrame(2000000, 1000000, 3000000, 1000000), rot: 5400000, flipH: true };
    const curve = createShape("c", geometry, frame, { fill: { kind: "none" }, adjustments });
    deck.slides.push(createSlide("s", [curve]));
    for (const byAnother of [false, true]) {
      const restored = last((await reopen(deck, byAnother)).deck);
      expect(restored).toMatchObject({ geometry, adjustments, frame });
      expect(shapeOutline(restored)).toEqual(shapeOutline(curve));
    }
  },
);
