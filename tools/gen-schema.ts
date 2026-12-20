// Generate the core and Office JSON Schemas and the static validators for core, Office and SmartArt.
// Run `pnpm gen-schema` after changing the source schemas. The schema-checks integration test compares
// generatedSchemaFiles() with the files in the repository.

import { mkdirSync, writeFileSync } from "node:fs";
import { deckJsonSchema, templateSetJsonSchema } from "../packages/core/src/json-schema.ts";
import { SCHEMA_VERSION, TEMPLATE_SET_VERSION } from "../packages/core/src/schema.ts";
import * as office from "../packages/extension-office/src/validation.ts";
import { DiagramData } from "../packages/extension-smartart/src/schema.ts";
import { schemaCheckCode } from "./schema-check-code.ts";

const json = (schema: unknown) => `${JSON.stringify(schema, null, 2)}\n`;

/** Each generated file, by its path from the repository root, with its content. */
export async function generatedSchemaFiles(): Promise<[string, string][]> {
  // One file per format, at the current version: $id names the version, and the diff of a new version shows what changed.
  return [
    ["packages/core/schema/deck.schema.json", json(deckJsonSchema())],
    ["packages/core/schema/template-set.schema.json", json(templateSetJsonSchema())],
    ["packages/core/src/schema-checks.generated.ts", await schemaCheckCode()],
    ["packages/extension-office/schema/deck.schema.json", json(office.deckJsonSchema())],
    ["packages/extension-office/schema/template-set.schema.json", json(office.templateSetJsonSchema())],
    ["packages/extension-office/src/schema-checks.generated.ts", await schemaCheckCode(office.checkSchemas, office.jsonSchemaOf)],
    ["packages/extension-smartart/src/schema-checks.generated.ts", await schemaCheckCode({ diagram: DiagramData })],
  ];
}

if (import.meta.main) {
  const root = new URL("../", import.meta.url);
  for (const [path, content] of await generatedSchemaFiles()) {
    mkdirSync(new URL(".", new URL(path, root)), { recursive: true });
    writeFileSync(new URL(path, root), content);
  }
  console.log(`wrote the schemas (deck v${SCHEMA_VERSION}, template set v${TEMPLATE_SET_VERSION}) and the static validators`);
}
