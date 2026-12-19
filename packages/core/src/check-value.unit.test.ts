import Type, { type TSchema } from "typebox";
import Value from "typebox/value";
import { expect, it } from "vitest";
import { timeBudget } from "../../../tools/timing-budget.ts";
import { checkValue, isJsonValue } from "./check-schemas.ts";
import { JsonValue } from "./schema.ts";
import { copyJson, freezeSnapshot } from "./snapshot.ts";

const values: unknown[] = [
  null,
  1,
  -0,
  Number.NaN,
  Number.POSITIVE_INFINITY,
  "text",
  true,
  undefined,
  { a: undefined },
  [undefined],
  new Array<unknown>(2).fill(1, 1),
  new Date(0),
  new Map(),
  Object.create(null),
  () => 1,
  1n,
  { [Symbol("key")]: 1 },
  new Uint8Array(2),
  { a: [1, Number.NaN] },
  Object.assign([1], { key: 2 }),
  { a: { b: [{ c: "x" }] } },
  [],
  {},
];

it("checks JSON values in a schema like Value.Check", () => {
  const defined = {
    json: JsonValue,
    record: Type.Object({ spec: Type.Record(Type.String(), JsonValue) }, { additionalProperties: false }),
    optional: Type.Object({ value: Type.Optional(JsonValue), count: Type.Number() }),
    array: Type.Array(JsonValue),
    none: Type.Object({ count: Type.Number() }),
    // Keywords next to the reference still apply.
    constrained: Type.Object({ value: { ...JsonValue, type: "array" } as TSchema }),
    // TypeBox checks a list keyword only when it holds an array.
    union: Type.Object({ value: Type.Union([Type.Literal("x"), JsonValue]) }),
    tuple: Type.Tuple([JsonValue, Type.Number()]),
    intersect: Type.Intersect([Type.Object({ value: JsonValue }), Type.Object({ count: Type.Number() })]),
    refined: Type.Refine(JsonValue, (value) => typeof value === "string"),
    "refined property": Type.Object({ value: Type.Refine(JsonValue, (value) => Array.isArray(value)) }),
    // A plain reference resolves to the definition next to another JsonValue.
    reference: Type.Object({ value: JsonValue, count: Type.Ref("JsonValue") }),
    unevaluated: { ...JsonValue, unevaluatedProperties: false } as TSchema,
    "unevaluated object": { ...Type.Object({ value: JsonValue }), unevaluatedProperties: false } as TSchema,
  };
  // An extension registry checks a frozen copy of the schema it received.
  const schemas = {
    ...defined,
    ...Object.fromEntries(Object.entries(defined).map(([name, schema]) => [`copied ${name}`, freezeSnapshot(copyJson(schema))])),
  };
  const inputs = [
    ...values,
    ...values.map((value) => ({ spec: { value } })),
    ...values.map((value) => ({ value, count: 1 })),
    { count: 1 },
    { value: [1], count: 1 },
    { value: "x", count: Number.NaN },
    { value: { a: Number.NaN }, count: [] },
    { value: 1, count: 2, extra: 3 },
    [1, 2],
    [{ a: Number.NaN }, 2],
    ["x", "y"],
    { spec: {}, extra: 1 },
    values,
  ];
  for (const [name, schema] of Object.entries(schemas))
    for (const input of inputs) expect(checkValue(schema, input), name).toBe(Value.Check(schema, input));
  for (const value of values) expect(isJsonValue(value)).toBe(Value.Check(JsonValue, value));
  // A schema can be a boolean.
  for (const schema of [true, false] as unknown as TSchema[])
    for (const input of inputs) expect(checkValue(schema, input)).toBe(Value.Check(schema, input));
});

it("checks a large data set without checking each nested value through the recursive schema", () => {
  // The shape of a map: 400 regions with 100 points each, about 600,000 characters. Value.Check took 2.6 s for it, and
  // checkValue takes about 10 ms. The budget leaves room for a machine that is busy with other tests, and CI records it
  // without failing.
  const schema = Type.Object({ spec: Type.Record(Type.String(), JsonValue) });
  const regions = Array.from({ length: 400 }, (_, region) => ({
    type: "Feature",
    properties: { value: region },
    geometry: { type: "Polygon", coordinates: [Array.from({ length: 101 }, (_, i) => [region + i / 7, i / 9])] },
  }));
  const data = { spec: { data: { values: regions }, mark: "geoshape" } };
  const start = performance.now();
  expect(checkValue(schema, data)).toBe(true);
  timeBudget("checkValue of a large data set", performance.now() - start, 500);
  expect(checkValue(schema, { spec: { data: { values: [...regions, { value: Number.NaN }] } } })).toBe(false);
});
