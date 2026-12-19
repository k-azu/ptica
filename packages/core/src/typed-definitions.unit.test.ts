import {
  type CustomElement,
  createDeck,
  createFrame,
  createSlide,
  defineCommand,
  defineCustomElement,
  ExtensionRegistry,
  findCustomElement,
  type JsonValue,
} from "@ptica/core/app-api";
import Type from "typebox";
import { expect, expectTypeOf, it } from "vitest";

// The type checks of this file run with `pnpm typecheck`. Each callback also asserts the inferred type of a key that the
// schema has, so that an `@ts-expect-error` cannot pass because the inference fell back to an untyped value.

const Kpi = Type.Object({ title: Type.String(), value: Type.Number() }, { additionalProperties: false });
const KpiInput = Type.Object({ title: Type.String() }, { additionalProperties: false });

const kpi = defineCustomElement({
  id: "test:kpi",
  version: 2,
  schema: Kpi,
  summarize(data) {
    expectTypeOf(data.title).toEqualTypeOf<string>();
    return data.title;
  },
  validate(data) {
    expectTypeOf(data.value).toEqualTypeOf<number>();
    // @ts-expect-error `unit` is not a key of the schema.
    return data.unit === undefined && data.value < 0 ? ["The value must not be negative."] : [];
  },
  migrate(data, from) {
    expectTypeOf(data).toEqualTypeOf<JsonValue>();
    return { title: `${String(data)} (v${from})`, value: 0 };
  },
  toNative(element) {
    expectTypeOf(element.data.title).toEqualTypeOf<string>();
    // @ts-expect-error `unit` is not a key of the schema.
    void element.data.unit;
    return [];
  },
  create: {
    description: "A KPI card.",
    schema: KpiInput,
    build(input) {
      expectTypeOf(input.title).toEqualTypeOf<string>();
      // @ts-expect-error `value` is a key of the element data, not of the input.
      void input.value;
      return { data: { title: input.title, value: 0 } };
    },
  },
});

const setTitle = defineCommand({
  name: "test.kpi.setTitle",
  description: "Sets the title of a KPI card.",
  schema: Type.Object({ elementId: Type.String(), title: Type.String() }, { additionalProperties: false }),
  execute(deck, input) {
    expectTypeOf(input.elementId).toEqualTypeOf<string>();
    // @ts-expect-error `id` is not a key of the schema.
    void input.id;
    const element = deck.slides.flatMap((slide) => slide.elements).find((el) => el.id === input.elementId);
    if (element?.type !== "custom") return [];
    return [
      { type: "setCustomData", elementId: input.elementId, dataVersion: element.dataVersion, data: { title: input.title, value: 1 } },
    ];
  },
});

it("rejects build results whose data does not fit the element schema", () => {
  const element = defineCustomElement({
    id: "test:kpi",
    version: 1,
    schema: Kpi,
    create: {
      description: "A KPI card.",
      schema: KpiInput,
      // @ts-expect-error the data has no `value`.
      build: () => ({ data: { title: "Sales" } }),
    },
  });
  expect(element.create?.description).toBe("A KPI card.");
});

it("returns the definitions unchanged", () => {
  const command = { name: "test.noop", description: "", schema: Type.Object({}), execute: () => [] };
  expect(defineCommand(command)).toBe(command);
  const element = { id: "test:empty", version: 1, schema: Type.Object({}) };
  expect(defineCustomElement(element)).toBe(element);
});

it("registers typed definitions in the untyped registry and calls them with checked values", () => {
  const registry = new ExtensionRegistry({ elements: [kpi], commands: [setTitle] });
  const created = registry.createElement("test:kpi", "card", { title: "Sales" }, createFrame(0, 0, 1000, 1000));
  expect(created.data).toEqual({ title: "Sales", value: 0 });
  expect(registry.summarize(created)).toBe("Sales");

  const deck = createDeck();
  deck.slides.push(createSlide("s", [created]));
  expect(registry.command("test.kpi.setTitle", deck, { elementId: "card", title: "Costs" })).toEqual([
    { type: "setCustomData", elementId: "card", dataVersion: 2, data: { title: "Costs", value: 1 } },
  ]);
  expect(() => registry.command("test.kpi.setTitle", deck, { elementId: "card", id: "card" })).toThrow(
    expect.objectContaining({ code: "extension-input" }),
  );

  const old = { ...created, dataVersion: 1, data: "Old" };
  deck.slides[0]!.elements = [old];
  const migrated = registry.prepare(deck).slides[0]!.elements[0] as CustomElement;
  expect(migrated.data).toEqual({ title: "Old (v1)", value: 0 });
});

it("gives a typed element the stored form and the untyped element JSON data", () => {
  const typed: CustomElement<{ title: string }> = {
    type: "custom",
    id: "card",
    name: "card",
    role: "none",
    description: "",
    frame: createFrame(0, 0, 1000, 1000),
    extension: "test:kpi",
    dataVersion: 1,
    data: { title: "Sales" },
    references: { assets: {}, elements: {} },
  };
  const stored: CustomElement = typed;
  expect(stored.data).toEqual({ title: "Sales" });
  expectTypeOf<CustomElement["data"]>().toEqualTypeOf<JsonValue>();
  expectTypeOf<CustomElement<unknown>["data"]>().toEqualTypeOf<JsonValue>();
});

it("finds a custom element of the definition's extension and version with the data typed by its schema", () => {
  const registry = new ExtensionRegistry({ elements: [kpi] });
  const card = registry.createElement("test:kpi", "card", { title: "Sales" }, createFrame(0, 0, 1000, 1000));
  const deck = createDeck();
  deck.slides.push(createSlide("s", [card, { ...card, id: "old", dataVersion: 1 }, { ...card, id: "other", extension: "test:other" }]));
  const found = findCustomElement(deck, "card", kpi);
  expectTypeOf(found).toEqualTypeOf<CustomElement<{ title: string; value: number }> | undefined>();
  expect(found?.data.title).toBe("Sales");
  expect(["old", "other", "missing"].map((id) => findCustomElement(deck, id, kpi))).toEqual([undefined, undefined, undefined]);
});
