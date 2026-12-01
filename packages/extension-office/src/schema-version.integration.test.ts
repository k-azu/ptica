// 保存形式（core）とOffice描画ビュー（extension-office）のスキーマの版の対応を、生成物と読み込みで照合する。
// 方針は packages/core/src/schema.ts の SCHEMA_VERSION のコメント。
import { readdirSync, readFileSync } from "node:fs";
import { createEmptyDeck, migrateDeck } from "@ptica/core/engine";
import { SCHEMA_VERSION, TEMPLATE_SET_VERSION } from "@ptica/core/schema";
import { expect, it } from "vitest";
import { deckJsonSchema, templateSetJsonSchema } from "./validation.ts";

const versions = (dir: URL, kind: string) =>
  readdirSync(dir)
    .map((name) => new RegExp(`^${kind}\\.v(\\d+)\\.schema\\.json$`).exec(name)?.[1])
    .filter((version): version is string => !!version)
    .map(Number)
    .sort((a, b) => a - b);
const core = new URL("../../core/schema/", import.meta.url),
  office = new URL("../schema/", import.meta.url);

it("Office描画ビューのスキーマは独立した版を持たず、core の保存形式の版を名乗る", () => {
  const schema = deckJsonSchema() as { $id: string; properties: { schemaVersion: { const: number } } };
  expect(schema.$id).toBe(`urn:cupptx:office:schema:deck:v${SCHEMA_VERSION}`);
  expect(schema.properties.schemaVersion.const).toBe(SCHEMA_VERSION);
  expect((templateSetJsonSchema() as { $id: string }).$id).toBe(`urn:cupptx:office:schema:template-set:v${TEMPLATE_SET_VERSION}`);
});

it("公開するスキーマの生成物は、現在の版まで揃い、Office の版は core の版の範囲に収まる", () => {
  const deck = versions(core, "deck");
  expect(deck).toEqual(Array.from({ length: SCHEMA_VERSION }, (_, i) => i + 1));
  expect(versions(core, "template-set").at(-1)).toBe(TEMPLATE_SET_VERSION);
  const officeDeck = versions(office, "deck");
  expect(officeDeck.at(-1)).toBe(SCHEMA_VERSION);
  expect(officeDeck.every((version) => deck.includes(version))).toBe(true);
  expect(versions(office, "template-set").at(-1)).toBe(TEMPLATE_SET_VERSION);
  // 現在の版の生成物は、生成元と一致する（pnpm gen-schema で更新する）。
  expect(JSON.parse(readFileSync(new URL(`deck.v${SCHEMA_VERSION}.schema.json`, office), "utf8"))).toEqual(deckJsonSchema());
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
