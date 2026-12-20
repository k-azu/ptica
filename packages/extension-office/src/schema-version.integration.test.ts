// Check the versions of the stored format (core) and the Office drawing view (extension-office) against the generated
// schemas and against loading. The policy is in the comment of SCHEMA_VERSION in packages/core/src/schema.ts.
import { readdirSync, readFileSync } from "node:fs";
import {
  deckJsonSchema as coreDeckJsonSchema,
  templateSetJsonSchema as coreTemplateSetJsonSchema,
  createEmptyDeck,
  migrateDeck,
} from "@ptica/core/engine";
import { SCHEMA_VERSION, TEMPLATE_SET_VERSION } from "@ptica/core/schema";
import { expect, it } from "vitest";
import { deckJsonSchema, templateSetJsonSchema } from "./validation.ts";

const core = new URL("../../core/schema/", import.meta.url),
  office = new URL("../schema/", import.meta.url);
const read = (dir: URL, name: string) => JSON.parse(readFileSync(new URL(name, dir), "utf8")) as { $id: string };

it("Office描画ビューのスキーマは独立した版を持たず、core の保存形式の版を名乗る", () => {
  const schema = deckJsonSchema() as { $id: string; properties: { schemaVersion: { const: number } } };
  expect(schema.$id).toBe(`urn:ptica:office:schema:deck:v${SCHEMA_VERSION}`);
  expect(schema.properties.schemaVersion.const).toBe(SCHEMA_VERSION);
  expect((templateSetJsonSchema() as { $id: string }).$id).toBe(`urn:ptica:office:schema:template-set:v${TEMPLATE_SET_VERSION}`);
});

it("publishes one schema per format at the current version, as pnpm gen-schema writes it", () => {
  for (const dir of [core, office]) expect(readdirSync(dir).sort()).toEqual(["deck.schema.json", "template-set.schema.json"]);
  expect(read(core, "deck.schema.json")).toEqual(coreDeckJsonSchema());
  expect(read(core, "deck.schema.json").$id).toBe(`urn:ptica:schema:deck:v${SCHEMA_VERSION}`);
  expect(read(core, "template-set.schema.json")).toEqual(coreTemplateSetJsonSchema());
  expect(read(core, "template-set.schema.json").$id).toBe(`urn:ptica:schema:template-set:v${TEMPLATE_SET_VERSION}`);
  expect(read(office, "deck.schema.json")).toEqual(deckJsonSchema());
  expect(read(office, "template-set.schema.json")).toEqual(templateSetJsonSchema());
});

it("保存形式は v1〜現在の版を読み、未来の版は読まない", () => {
  // 旧版は文書の骨組み（版だけが違う空の文書）で、読み込み時に現在の版へ揃うことを確かめる。
  const { schemaVersion: _, ...empty } = createEmptyDeck();
  for (let version = 1; version <= SCHEMA_VERSION; version++) {
    const deck = migrateDeck({ ...empty, schemaVersion: version });
    expect(deck.schemaVersion, `v${version}`).toBe(SCHEMA_VERSION);
  }
  expect(() => migrateDeck({ ...empty, schemaVersion: SCHEMA_VERSION + 1 })).toThrow("Unsupported document schema version.");
});
