import { createDeck, createFrame, createSlide } from "@ptica/core";
import Type from "typebox";
import { expect, it } from "vitest";
import type { CustomElement } from "./drawing-view.ts";
import { ExtensionRegistry } from "./extensions.ts";
import { freezeSnapshot } from "./snapshot.ts";

const card = (id: string, data: { value: number }): CustomElement => ({
  type: "custom",
  id,
  name: id,
  role: "none",
  description: "",
  frame: createFrame(0, 0, 1000, 1000),
  extension: "test:card",
  dataVersion: 1,
  data,
  references: { assets: {}, elements: {} },
});

it("reports a problem of shared frozen data for each element", () => {
  // The registry remembers the check of frozen data, which elements of a snapshot can share.
  const validated: number[] = [];
  const registry = new ExtensionRegistry({
    elements: [
      {
        id: "test:card",
        version: 1,
        schema: Type.Object({ value: Type.Number() }, { additionalProperties: false }),
        validate: (data) => {
          const value = (data as { value: number }).value;
          validated.push(value);
          return value > 1 ? [`Too large: ${value}`] : [];
        },
      },
    ],
  });
  const shared = { value: 2 };
  const deck = createDeck();
  deck.slides.push(createSlide("a", [card("c1", shared), card("c2", shared)]));
  const frozen = freezeSnapshot(deck);
  for (let i = 0; i < 2; i++)
    expect(registry.diagnostics(frozen).map((d) => [d.code, d.path])).toEqual([
      ["extension-data", ["elements", "c1"]],
      ["extension-data", ["elements", "c2"]],
    ]);
  expect(validated).toEqual([2]);
});
