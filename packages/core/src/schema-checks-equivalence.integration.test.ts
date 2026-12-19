import { expect, it } from "vitest";

// Time is not under test. Building the validators from the canonical schemas takes about 6 s alone and 12-18 s in a
// full run, so allow about five times that and still detect a hang.
it("generated validators accept and reject the same inputs as their source schemas", { timeout: 90_000 }, async () => {
  const { default: Value } = await import("typebox/value");
  const { checkSchemas } = await import("./check-schemas.ts");
  const { schemaChecks } = await import("./schema-checks.generated.ts");
  const { createDeck, createSlide, createTable, createFrame, createGroup } = await import("@ptica/core/app-api");
  const deck = createDeck();
  deck.slides.push(createSlide("s", [createTable("t", createFrame(0, 0, 100000, 100000), 2, 2)]));
  const table = deck.slides[0]!.elements[0]!;
  const custom = {
    type: "custom",
    id: "c",
    name: "c",
    role: "none",
    description: "",
    frame: createFrame(0, 0, 100000, 100000),
    extension: "test:card",
    dataVersion: 1,
    data: { values: [1, "a", null] },
    references: { assets: {}, elements: {} },
  };
  const { data: _, ...withoutData } = custom;
  for (const [name, schema] of Object.entries(checkSchemas)) {
    const check = schemaChecks[name as keyof typeof schemaChecks];
    for (const value of [
      undefined,
      null,
      {},
      [],
      deck,
      table,
      createGroup("group", [table]),
      { ...createGroup("header", [table]), children: [{}] },
      { table },
      { deck },
      { type: "deleteElement", elementId: "a" },
      { ...deck, extra: true },
      custom,
      withoutData,
      { ...custom, data: Number.NaN },
      { ...custom, data: undefined },
      { ...custom, dataVersion: -1 },
      { ...deck, slides: [{ ...deck.slides[0], elements: [{ ...table, cells: [] }] }] },
      { type: "insertSlide", index: 0, slide: deck.slides[0] },
      { type: "setElementProps", elementId: "t", props: { frame: { x: NaN, y: 0, cx: 1, cy: 1 } } },
      // Values that only the JSON value check tells apart.
      Number.NaN,
      { a: [1, Number.POSITIVE_INFINITY] },
      { a: undefined },
      new Array<unknown>(2).fill(1, 1),
      new Date(0),
      Object.create(null),
      () => 1,
      1n,
    ]) {
      expect(check(value), name).toBe(Value.Check(schema, value));
    }
  }
});
