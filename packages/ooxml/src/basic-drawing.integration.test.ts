import * as basic from "@ptica/core";
import type { Fill } from "@ptica/core/engine";
import { Ajv2020 } from "ajv/dist/2020.js";
import { expect, it } from "vitest";
import { basicDrawing } from "./basic-drawing.ts";

// Compiles the published JSON Schemas with Ajv as an independent validator.
// It takes over a second in a full run, so give it room under concurrent load.
const HEAVY_TEST_TIMEOUT = 15_000;

const frame = basic.createFrame(0, 0, 10000, 10000);
const gradient = {
  kind: "gradient",
  angle: 0,
  scaled: false,
  stops: [
    { position: 0, color: { kind: "rgb", value: "112233" } },
    { position: 100000, color: { kind: "rgb", value: "FFFFFF" } },
  ],
  path: { kind: "circle", focus: { left: 50000, top: 50000, right: 50000, bottom: 50000 } },
} satisfies Fill;
function page() {
  const deck = basic.createEmptyDeck();
  deck.slides.push(basic.createSlide("s", [basic.createGroup("g", [basic.createShape("a", "triangle", frame, { fill: gradient })])]));
  return deck;
}
it("原本の背景・表のセル・入れ子の図形を同じ診断で検出し、元の文書を変えない", { timeout: HEAVY_TEST_TIMEOUT }, () => {
  const deck = page(),
    table = basic.createTable("t", frame, 1, 1);
  const fill = { ...gradient, rotWithShape: false };
  const rich = {
    ...deck,
    masters: [{ id: "m", name: "M", background: fill, elements: [{ ...table, cells: table.cells.map((c) => ({ ...c, fill })) }] }],
  };
  const { deck: projected, diagnostics } = basicDrawing(rich);
  expect(diagnostics.map((d) => d.path)).toEqual([
    ["masters", 0, "background"],
    ["masters", 0, "elements", 0, "cells", 0, "fill"],
  ]);
  expect(rich.masters[0]?.background.rotWithShape).toBe(false);
  expect(new Ajv2020({ strict: false }).validate(basic.deckJsonSchema(), projected)).toBe(true);
  expect(basicDrawing(projected).deck).toBe(projected);
});
