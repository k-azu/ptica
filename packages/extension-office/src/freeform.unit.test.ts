import { shapeOutline } from "@ptica/core/engine";
import { expect, it } from "vitest";
import { createEmptyDeck, createFreeform, createSlide, validateDeck } from "./model.ts";

it("指定した制御点を持つパスを、図形の枠へ正規化して作る", () => {
  const shape = createFreeform("curve", [
    { x: 100, y: 200, outgoing: { x: 150, y: 50 } },
    { x: 400, y: 200, incoming: { x: 350, y: 50 } },
  ]);
  expect(shape.frame).toMatchObject({ x: 100, y: 50, cx: 300, cy: 150 });
  expect(shapeOutline(shape).paths[0]!.d).toBe("M 0 150 C 50 0 250 0 300 150");
  expect(shape.fill.kind).toBe("none");
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [shape]));
  expect(validateDeck(deck)).toEqual([]);
  expect(
    createFreeform(
      "closed",
      [
        { x: 0, y: 0 },
        { x: 100, y: 0 },
        { x: 100, y: 100 },
      ],
      true,
    ).customGeometry!.paths[0]!.commands.at(-1),
  ).toEqual(["close"]);
  expect(() => createFreeform("bad", [{ x: 1, y: 1 }])).toThrow(/2–1000/);
  expect(() =>
    createFreeform("bad", [
      { x: 0, y: 0 },
      { x: 1.2, y: 2 },
    ]),
  ).toThrow(/integer/);
});
