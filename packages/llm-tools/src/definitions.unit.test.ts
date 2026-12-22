import { expect, it } from "vitest";
import { toolDefinitions } from "./definitions.ts";

/**
 * Size limits in the advertised tool definitions. An agent that meets one has to cut the user's words or split its
 * work, so a limit needs a measured cost (decision of 2026-12-17). Identifiers are left out of this list: they carry
 * the identifier limit of the document schema, which a document cannot exceed anyway.
 */
const ALLOWED: Record<string, string> = {
  // Older than the decision: reading many elements at once returns their full values, which can fill a turn.
  "read_deck.properties.elementIds maxItems": "50",
  // Older than the decision: one string for each slot of the same kind on one slide.
  "propose_edits.properties.edits.items.anyOf[addSlide].properties.placeholders.patternProperties.^[a-zA-Z]+$.anyOf[1] maxItems": "1000",
  // Older than the decision: the elements of one slide that fitText measures again.
  "propose_edits.properties.edits.items.anyOf[fitText].properties.elementIds maxItems": "1000",
  // Older than the decision: a search phrase, not content.
  "get_edit_schema.properties.query maxLength": "200",
};

const isIdentifier = (node: Record<string, unknown>) => node.type === "string" && typeof node.pattern === "string";

function limits(node: unknown, path: string, out: Record<string, string>): void {
  if (Array.isArray(node)) {
    node.forEach((item, i) => {
      const type = (item as { properties?: { type?: { const?: unknown } } } | null)?.properties?.type?.const;
      limits(item, `${path}[${typeof type === "string" ? type : i}]`, out);
    });
    return;
  }
  if (!node || typeof node !== "object") return;
  const schema = node as Record<string, unknown>;
  for (const [key, value] of Object.entries(schema)) {
    if (key === "maxLength" || key === "maxItems") {
      if (!(key === "maxLength" && isIdentifier(schema))) out[`${path} ${key}`] = String(value);
    } else limits(value, `${path}.${key}`, out);
  }
}

it("puts no size limit on what an agent sends, except the ones listed with their reasons", () => {
  const found: Record<string, string> = {};
  for (const definition of toolDefinitions()) limits(definition.input_schema, definition.name, found);
  expect(found).toEqual(ALLOWED);
});
