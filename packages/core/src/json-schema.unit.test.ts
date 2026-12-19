import { jsonSchemaOf } from "@ptica/core/app-api";
import Type from "typebox";
import { expect, it } from "vitest";
import { Paragraph } from "./schema.ts";

it("keeps no definitions for a schema without references to shared types", () => {
  const schema = jsonSchemaOf(Type.Object({ name: Type.String(), count: Type.Integer({ minimum: 0 }) }));
  expect(schema.$defs).toEqual({});
  expect(JSON.stringify(schema)).not.toContain("$ref");
});

it("keeps the referenced shared types for a schema that uses them", () => {
  const schema = jsonSchemaOf(Type.Object({ paragraph: Paragraph }));
  expect(schema.properties).toEqual({ paragraph: { $ref: "#/$defs/Paragraph" } });
  expect(Object.keys(schema.$defs as object)).toContain("Paragraph");
});
