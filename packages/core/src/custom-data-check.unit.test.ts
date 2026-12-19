import { createDeck, createFrame, createSlide } from "@ptica/core";
import Type from "typebox";
import { expect, it, vi } from "vitest";
import { makeCheckSchemas } from "./check-schemas.ts";
import type { CustomElement } from "./drawing-view.ts";
import { Editor } from "./editor.ts";
import { checkSlideSchema } from "./initialize.ts";
import * as Core from "./schema.ts";
import { schemaChecks } from "./schema-checks.generated.ts";
import { freezeSnapshot } from "./snapshot.ts";

const chart = (x: number, data: unknown): CustomElement => ({
  type: "custom",
  id: "chart",
  name: "chart",
  role: "none",
  description: "",
  frame: createFrame(x, 0, 1000, 1000),
  extension: "test:chart",
  dataVersion: 1,
  data: data as CustomElement["data"],
  references: { assets: {}, elements: {} },
});

/** Frozen data that counts how often its keys are read. */
function counted(value: object): { data: object; reads: () => number } {
  let reads = 0;
  const data = new Proxy(Object.freeze(value), {
    ownKeys(target) {
      reads++;
      return Reflect.ownKeys(target);
    },
  });
  return { data, reads: () => reads };
}

it("checks the frozen data of a moved custom element once", () => {
  // The data of a chart can be large. A drag moves the element on every step and keeps its data.
  const { data, reads } = counted({ values: Object.freeze([Object.freeze({ x: 1 })]) });
  // Count the reads of the check alone, since freezing a slide also asks whether the data is frozen.
  const check = (x: number) => {
    const slide = freezeSnapshot(createSlide("s", [chart(x, data)]));
    const before = reads();
    expect(checkSlideSchema(slide)).toBe(true);
    return reads() - before;
  };
  expect(check(0)).toBeGreaterThan(0);
  expect(check(100)).toBe(0);
  expect(check(200)).toBe(0);
});

it("still checks data that is not frozen, and the rest of a moved custom element", () => {
  const data = { values: [{ x: 1 }] };
  const slide = createSlide("s", [chart(0, data)]);
  expect(checkSlideSchema(slide)).toBe(true);
  data.values.push({ x: Number.NaN });
  expect(checkSlideSchema(slide)).toBe(false);
  expect(checkSlideSchema(freezeSnapshot(createSlide("s", [chart(0, { values: [Number.NaN] })])))).toBe(false);
  const frozen = freezeSnapshot(createSlide("s", [chart(0, { values: [1] })]));
  expect(checkSlideSchema(frozen)).toBe(true);
  const element = frozen.elements[0] as CustomElement;
  expect(checkSlideSchema(freezeSnapshot(createSlide("s", [{ ...element, dataVersion: -1 }])))).toBe(false);
  expect(checkSlideSchema(freezeSnapshot(createSlide("s", [{ ...element, frame: createFrame(Number.NaN, 0, 1, 1) }])))).toBe(false);
});

it("checks the data of a custom element once while an editor without a drawing view drags it", () => {
  // The editor checks a proposed edit before it freezes the result, so the moved element is not frozen yet. Its data is
  // the frozen data of the previous version. The editor copies the deck it receives, so counted data cannot reach it,
  // and a model's own json check is not the one the slide check calls. Counting calls of the generated check is the
  // only way to see how often the data is checked.
  const deck = createDeck();
  deck.slides.push(createSlide("s", [chart(0, { values: [{ x: 1 }] })]));
  const editor = new Editor(deck);
  const data = (editor.deck.slides[0]!.elements[0] as CustomElement).data;
  const json = vi.spyOn(schemaChecks, "json");
  try {
    for (const x of [100, 200, 300]) {
      const operations = [{ type: "setElementProps" as const, elementId: "chart", props: { frame: createFrame(x, 0, 1000, 1000) } }];
      expect(editor.propose({ baseVersion: editor.version, operations }).errors).toEqual([]);
    }
    expect(json.mock.calls.filter(([value]) => value === data)).toHaveLength(1);
  } finally {
    json.mockRestore();
  }
});

it("checks the data apart from the element only for a model whose data is a JsonValue", () => {
  expect(makeCheckSchemas(Core, {})).toHaveProperty("customHeader");
  // A model with stricter data keeps checking the whole element, so its data schema still applies.
  const data = Type.Object({ values: Type.Array(Type.Number()) });
  const strict = { ...Core.CustomElement, properties: { ...Core.CustomElement.properties, data } };
  expect(makeCheckSchemas({ ...Core, CustomElement: strict }, {})).not.toHaveProperty("customHeader");
  // A schema without properties, such as an intersection, is checked as a whole as well.
  const combined = Type.Intersect([Core.CustomElement, Type.Object({ data: data })]);
  expect(makeCheckSchemas({ ...Core, CustomElement: combined }, {})).not.toHaveProperty("customHeader");
});

it("checks again data that is frozen only on the outside", () => {
  // A host can return such data from its drawing, and freezing the element does not freeze what is already frozen.
  const values: number[] = [1];
  const data = Object.freeze({ values });
  expect(checkSlideSchema(freezeSnapshot(createSlide("s", [chart(0, data)])))).toBe(true);
  values.push(Number.NaN);
  expect(checkSlideSchema(freezeSnapshot(createSlide("s", [chart(100, data)])))).toBe(false);
});
