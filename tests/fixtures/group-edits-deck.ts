// Turned groups after the edits that a person makes inside them and to several elements as one.
import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createShape,
  createSlide,
  type Deck,
  deleteElements,
  duplicateElements,
  Editor,
  moveBy,
  type Operation,
  resizeSelection,
  rotateSelection,
  slideSpace,
} from "@ptica/core/engine";

const CM = 360000;
const box = (id: string, x: number, y: number) => createShape(id, "roundRect", createFrame(x * CM, y * CM, 3 * CM, 2 * CM), { name: id });

export function groupEditsDeck(): Deck {
  const deck = createEmptyDeck();
  const inner = createGroup("inner", [box("c", 3, 8), box("d", 8, 9), box("gone", 12, 9)], { rot: 20 * 60000, name: "inner" });
  deck.slides.push(
    createSlide("s", [createGroup("outer", [box("a", 3, 3), box("b", 8, 4), inner], { rot: 30 * 60000, flipH: true }), box("e", 22, 4)]),
  );
  const editor = new Editor(deck);
  const edit = (operations: Operation[]) => {
    const result = editor.transact({ operations });
    if (!result.ok) throw new Error(result.errors.map(({ message }) => message).join("\n"));
  };
  /** Edits elements in the coordinates of the slide. */
  const onSlide = (ids: string[], run: (deck: Deck) => Operation[]) => {
    const space = slideSpace(editor.deck, ids);
    edit(space.operations(run(space.deck)));
  };
  // Out of the group on the left, so that it grows to the side of its first corner.
  onSlide(["a"], (deck) => moveBy(deck, ["a"], -2 * CM, -CM));
  onSlide(["c", "d"], (deck) => resizeSelection(deck, ["c", "d"], "se", 2 * CM, 2 * CM));
  onSlide(["d"], (deck) => rotateSelection(deck, ["d"], 15 * 60000));
  edit(deleteElements(editor.deck, ["gone"]));
  edit(duplicateElements(editor.deck, ["b"], 0, 3 * CM));
  edit(rotateSelection(editor.deck, ["outer", "e"], 10 * 60000));
  return editor.deck;
}
