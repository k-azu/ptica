import { setConnectorKind } from "@ptica/core/engine";
import {
  addConnector,
  createEmptyDeck,
  createFrame,
  createShape,
  createSlide,
  type Deck,
  Editor,
  moveShapeAdjustment,
  type Operation,
  type ShapeElement,
  shapeAdjustmentHandles,
} from "@ptica/extension-office/model";

const SIDES = ["top", "right", "bottom", "left"] as const;

/** A slide with a curve between two shapes for every pair of sides. Every second curve is bent by hand. */
export function curvesDeck(): Deck {
  const deck = createEmptyDeck();
  for (const from of SIDES)
    for (const to of SIDES)
      deck.slides.push(
        createSlide(`${from}-${to}`, [
          createShape(`${from}-${to}-a`, "rect", createFrame(1000000, 1000000, 1000000, 1000000)),
          createShape(`${from}-${to}-b`, "rect", createFrame(4000000, 3000000, 1000000, 1000000)),
        ]),
      );
  const editor = new Editor(deck);
  const edit = (operations: Operation[]) => {
    const result = editor.transact({ operations });
    if (!result.ok) throw new Error(result.errors.map(({ message }) => message).join("\n"));
  };
  for (const [index, { id }] of deck.slides.entries()) {
    const curve = () => editor.deck.slides[index]!.elements[2] as ShapeElement;
    const [startSide, endSide] = id.split("-") as [(typeof SIDES)[number], (typeof SIDES)[number]];
    edit(addConnector(editor.deck, `${id}-c`, `${id}-a`, `${id}-b`, "straight", { startSide, endSide }));
    edit(setConnectorKind(editor.deck, curve(), "curved"));
    const [handle] = shapeAdjustmentHandles(curve());
    if (handle && index % 2) edit(moveShapeAdjustment(curve(), 0, { x: handle.x + 200000, y: handle.y + 200000 }));
  }
  return editor.deck;
}
