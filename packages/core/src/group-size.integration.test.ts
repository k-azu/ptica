import {
  contentFrame,
  createEmptyDeck,
  createFrame,
  createGroup,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextRun,
  type Deck,
  degrees,
  Editor,
  type Frame,
  locateElement,
  type ShapeElement,
  setElementFrame,
  solidLine,
  validateDeck,
} from "@ptica/core/engine";
import { expect, it } from "vitest";

const group = (turn: Partial<Frame> = {}) => {
  const deck = createEmptyDeck();
  const text = createTextBody([createParagraph([createTextRun("A", { size: 1200 })])]);
  deck.slides.push(
    createSlide("s", [
      createGroup(
        "g",
        [
          createShape("a", "rect", createFrame(1000000, 1000000, 1000000, 500000), {
            text,
            line: { ...solidLine({ kind: "none" }), width: 12700 },
          }),
          createShape("b", "rect", createFrame(3000000, 2000000, 1000000, 1000000)),
        ],
        turn,
      ),
    ]),
  );
  return deck;
};
const shown = (deck: Deck) => contentFrame(locateElement(deck, "g")!.element);
const near = (actual: Frame, expected: Partial<Frame>) => {
  for (const [key, value] of Object.entries(expected))
    if (typeof value === "number") expect(Math.abs((actual[key as keyof Frame] as number) - value), key).toBeLessThanOrEqual(2);
    else expect(actual[key as keyof Frame], key).toBe(value);
};

it.each([
  ["upright", {}],
  ["turned and flipped", { rot: degrees(30), flipH: true }],
] as const)("scales a group that is %s with what is in it, and keeps its place", (_name, turn) => {
  const editor = new Editor(group(turn));
  const before = shown(editor.deck);
  expect(before.cx).toBe(3000000);
  expect(editor.transact({ operations: setElementFrame(editor.deck, "g", { cx: 4500000 }) }).ok).toBe(true);
  expect(validateDeck(editor.deck)).toEqual([]);
  near(shown(editor.deck), { ...before, cx: 4500000, cy: 3000000 });
  const a = locateElement(editor.deck, "a")!.element as ShapeElement;
  expect(a.frame).toMatchObject({ cx: 1500000, cy: 750000 });
  expect(a.line).toMatchObject({ width: 19050 });
  expect(a.text!.paragraphs[0]!.inlines[0]!.style.size).toBe(1800);
  expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(group(turn));
});

it("takes the ratio of a group from its height too, and the rest of the patch after it", () => {
  const editor = new Editor(group());
  const patch = { x: 200000, cy: 1000000, rot: degrees(90) };
  expect(editor.transact({ operations: setElementFrame(editor.deck, "g", patch) }).ok).toBe(true);
  near(shown(editor.deck), { x: 200000, y: 1000000, cx: 1500000, cy: 1000000, rot: degrees(90) });
});

it("leaves the size of a group that has none on that side", () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createGroup("g", [createShape("a", "line", createFrame(1000000, 1000000, 0, 2000000))])]));
  const editor = new Editor(deck);
  expect(editor.transact({ operations: setElementFrame(deck, "g", { cx: 500000, x: 300000 }) }).ok).toBe(true);
  near(shown(editor.deck), { x: 300000, y: 1000000, cx: 0, cy: 2000000 });
});
