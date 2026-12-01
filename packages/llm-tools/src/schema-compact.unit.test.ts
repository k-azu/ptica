import { jsonSchemaOf } from "@ptica/core/engine";
import { Value } from "typebox/value";
import { expect, it } from "vitest";
import { COMMANDS } from "./definitions.ts";
import { compactSchema } from "./schema-compact.ts";

// Builds the JSON Schemas of every operation and compiles them with Ajv.
// It takes over a second in a full run, so give it room under concurrent load.
const HEAVY_TEST_TIMEOUT = 15_000;

it("列挙をenumにまとめ、重複した部品を$defsへ移しても、同じ値を受け付け同じ値を拒否する", { timeout: HEAVY_TEST_TIMEOUT }, () => {
  const samples: unknown[] = [
    {
      type: "addContent",
      slideId: "s",
      content: {
        type: "shape",
        id: "a",
        geometry: "diamond",
        x: 1,
        y: 1,
        width: 10,
        height: 10,
        text: "x",
        color: "accent1",
        fill: "1F3864",
      },
    },
    { type: "addContent", slideId: "s", content: { type: "shape", id: "a", geometry: "noSuchShape", height: 10 } },
    { type: "addContent", slideId: "s", content: { type: "text", id: "a", text: "x", color: "accent9" } },
    { type: "addContent", slideId: "s", content: { type: "text", id: "a", text: "x", fill: null, line: { color: "dk1", width: 2 } } },
    { type: "addConnector", id: "c", startId: "a", endId: "b", startSide: "bottom", endSide: "top", arrow: { end: "triangle" } },
    { type: "addConnector", id: "c", startId: "a", endId: "b", routing: "auto" },
    ...["diamond", "not-a-geometry"].map((geometry) => ({
      type: "composeSlide",
      slideId: "s",
      withinPlaceholder: "body",
      layout: { type: "columns", children: [{ type: "rows", children: [{ type: "shape", id: "box", geometry, height: 40 }] }] },
    })),
    { type: "addConnector", id: "c", startId: "a", endId: "b", startSide: "middle" },
    { type: "addStandardMaster", id: "m", colors: { accent1: "1F3864" }, title: { fontSize: 30, color: "lt1", align: "center" } },
    { type: "addStandardMaster", id: "m", title: { align: "justify" } },
    { type: "setTextStyle", target: { elementId: "a" }, style: { fontSize: 12, color: { kind: "theme", value: "accent1" } } },
  ];
  let checked = 0;
  for (const [type, schema] of Object.entries(COMMANDS)) {
    const own = samples.filter((s) => (s as { type: string }).type === type);
    // スキーマの生成は重いので、比較に使う操作だけを作る。全操作の生成は tools.integration.test.ts で検査する。
    if (!own.length) continue;
    const original = jsonSchemaOf(schema);
    const compact = compactSchema(original, { hoist: true });
    for (const sample of own) {
      expect(Value.Check(compact, sample), `${type}: ${JSON.stringify(sample)}`).toBe(Value.Check(original, sample));
      checked++;
    }
  }
  expect(checked).toBe(samples.length);
  // 実際に短くなっている。
  const before = JSON.stringify(jsonSchemaOf(COMMANDS.addContent)).length;
  expect(JSON.stringify(compactSchema(jsonSchemaOf(COMMANDS.addContent), { hoist: true })).length).toBeLessThan(before * 0.8);
});

it("keeps schema-shaped example data literal and preserves deep reference targets", () => {
  const example = { anyOf: [{ const: "a" }, { const: "b" }] };
  const member = { type: "object", properties: { key: { type: "string", description: "detail".repeat(75) } } };
  const schema = {
    type: "object",
    examples: [example],
    properties: { a: member, b: member, c: { $ref: "#/properties/a/properties/key" } },
  };
  expect(compactSchema(schema, { hoist: true })).toEqual(schema);
});
