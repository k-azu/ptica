import * as basic from "@ptica/core";
import { type Fill, type Operation, createShape as officeShape } from "@ptica/core/engine";
import storedSchema from "@ptica/core/schema/deck.v9.schema.json" with { type: "json" };
import { Ajv2020 } from "ajv/dist/2020.js";
import { expect, it } from "vitest";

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
it("保存スキーマ・初期化・提案・確定・Undoで同じ図形と塗りの範囲を使う", { timeout: HEAVY_TEST_TIMEOUT }, async () => {
  const deck = page(),
    schema = basic.deckJsonSchema();
  expect(schema).toEqual(storedSchema);
  expect(JSON.stringify(schema)).not.toContain('"customGeometry"');
  const accepts = new Ajv2020({ strict: false }).compile(schema);
  expect(accepts(deck)).toBe(true);
  const office = structuredClone(deck);
  // Simulate a stored document that uses an unsupported shape.
  Object.assign(office.slides[0]!, { elements: [officeShape("star", "star5", frame)] });
  expect(accepts(office)).toBe(false);
  expect(basic.validateDeck(office)).toContainEqual(
    expect.objectContaining({ code: "basic-geometry", path: ["slides", 0, "elements", 0, "geometry"] }),
  );
  expect(() => new basic.Editor(office)).toThrow(/basic-geometry/);
  await expect(basic.Editor.create(office, { yieldControl: async () => {} })).rejects.toThrow(/basic-geometry/);
  const editor = await basic.Editor.create(deck, { yieldControl: async () => {} }),
    initial = editor.deck;
  const operations: Operation[] = [{ type: "setElementProps", elementId: "a", props: { fill: { ...gradient, flip: "xy" } } }];
  const rejected = editor.propose({ baseVersion: 0, operations });
  expect(rejected.errors[0]?.code).toBe("invalid-operation");
  const erased = [...operations, { type: "setElementProps" as const, elementId: "a", props: { fill: gradient } }];
  expect(basic.validateOperations(erased)).toContainEqual(
    expect.objectContaining({ code: "invalid-operation", path: ["operations", 0, "props", "fill", "flip"] }),
  );
  const flip = expect.objectContaining({ code: "invalid-operation", path: ["operations", 0, "props", "fill", "flip"] });
  expect(editor.transact({ operations: erased })).toMatchObject({ ok: false, errors: expect.arrayContaining([flip]) });
  expect(editor.transact({ operations })).toMatchObject({ ok: false, errors: expect.arrayContaining([flip]) });
  expect(editor.deck).toBe(initial);
  expect(editor.version).toBe(0);
  expect(editor.transact({ operations: [{ type: "setElementProps", elementId: "a", props: { geometry: "ellipse" } }] }).ok).toBe(true);
  expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(initial);
  expect(editor.redo()?.ok).toBe(true);
});
