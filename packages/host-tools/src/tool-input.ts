// The input of the host's tools. One TypeBox schema serves both as the published definition (JSON Schema) and as the
// check at run time. A handwritten check could disagree with the definition: it would reject input that the AI sent as
// defined, or accept input that the definition does not allow.
import { schemaErrors } from "@ptica/extension-office/app-api";
import type { Static, TSchema } from "typebox";
import { Value } from "typebox/value";
import { toolError } from "./tool-error.ts";

/** The published definition. A TypeBox schema is JSON Schema, so it is passed on without its internal markers. */
export const publicSchema = (schema: TSchema): Record<string, unknown> => JSON.parse(JSON.stringify(schema));

/** Throws an invalid-input error when the value does not match the schema, with diagnostics that show what to fix. */
export function checkInput<T extends TSchema>(schema: T, input: unknown, message: string): Static<T> {
  if (Value.Check(schema, input)) return input as Static<T>;
  throw toolError("invalid-input", message, { diagnostics: schemaErrors(schema, input, "invalid-input", []) });
}
