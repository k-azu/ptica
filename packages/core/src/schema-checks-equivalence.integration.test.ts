import { expect, it } from "vitest";

// Time is not under test. Building the validators from the canonical schemas takes about 6 s alone and 12-18 s in a
// full run, so allow about five times that and still detect a hang.
it("共通定義を参照する生成検証器は正本と同じ入力を受理・拒否する", { timeout: 90_000 }, async () => {
  const { default: Value } = await import("typebox/value");
  const { checkSchemas } = await import("./check-schemas.ts");
  const { schemaChecks } = await import("./schema-checks.generated.ts");
  const { createDeck, createSlide, createTable, createFrame, createGroup } = await import("./index.ts");
  const deck = createDeck();
  deck.slides.push(createSlide("s", [createTable("t", createFrame(0, 0, 100000, 100000), 2, 2)]));
  const table = deck.slides[0]!.elements[0]!;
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
      { ...deck, slides: [{ ...deck.slides[0], elements: [{ ...table, cells: [] }] }] },
      { type: "insertSlide", index: 0, slide: deck.slides[0] },
      { type: "setElementProps", elementId: "t", props: { frame: { x: NaN, y: 0, cx: 1, cy: 1 } } },
    ]) {
      expect(check(value), name).toBe(Value.Check(schema, value));
    }
  }
});
