// Generate the core and Office JSON Schemas and the static validators for core, Office and SmartArt.
// Run `pnpm gen-schema` after changing the source schemas.

import { mkdirSync, writeFileSync } from "node:fs";
import { deckJsonSchema, templateSetJsonSchema } from "../packages/core/src/json-schema.ts";
import { SCHEMA_VERSION, TEMPLATE_SET_VERSION } from "../packages/core/src/schema.ts";
import * as office from "../packages/extension-office/src/validation.ts";
import { DiagramData } from "../packages/extension-smartart/src/schema.ts";
import { schemaCheckCode } from "./schema-check-code.ts";

const dir = new URL("../packages/core/schema/", import.meta.url);
mkdirSync(dir, { recursive: true });
writeFileSync(new URL(`deck.v${SCHEMA_VERSION}.schema.json`, dir), `${JSON.stringify(deckJsonSchema(), null, 2)}\n`);
console.log(`wrote packages/core/schema/deck.v${SCHEMA_VERSION}.schema.json`);
writeFileSync(new URL(`template-set.v${TEMPLATE_SET_VERSION}.schema.json`, dir), `${JSON.stringify(templateSetJsonSchema(), null, 2)}\n`);
console.log(`wrote packages/core/schema/template-set.v${TEMPLATE_SET_VERSION}.schema.json`);

writeFileSync("packages/core/src/schema-checks.generated.ts", await schemaCheckCode());
const officeDir = new URL("../packages/extension-office/schema/", import.meta.url);
mkdirSync(officeDir, { recursive: true });
writeFileSync(new URL(`deck.v${SCHEMA_VERSION}.schema.json`, officeDir), JSON.stringify(office.deckJsonSchema(), null, 2) + "\n");
writeFileSync(
  new URL(`template-set.v${TEMPLATE_SET_VERSION}.schema.json`, officeDir),
  JSON.stringify(office.templateSetJsonSchema(), null, 2) + "\n",
);
writeFileSync("packages/extension-office/src/schema-checks.generated.ts", await schemaCheckCode(office.checkSchemas, office.jsonSchemaOf));

writeFileSync("packages/extension-smartart/src/schema-checks.generated.ts", await schemaCheckCode({ diagram: DiagramData }));
