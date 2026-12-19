import { createHash } from "node:crypto";
import { readFile } from "node:fs/promises";
import { fileURLToPath } from "node:url";
import { type GeneratedCase, generate } from "./generate.ts";
import { groupTextCase } from "./group-text-case.ts";
import { inheritanceCase } from "./inheritance-case.ts";
import type { Inventory } from "./inventory.ts";
import { layoutCase } from "./layout-case.ts";
import { tableStyleCase } from "./table-style-case.ts";

export const ROOT = fileURLToPath(new URL("../../", import.meta.url));
export const hash = (data: Uint8Array | string) => createHash("sha256").update(data).digest("hex");

export interface Fixture {
  id: string;
  functional?: boolean;
  sha256: string;
  source:
    | { kind: "generated"; config: GeneratedCase }
    | { kind: "inheritance"; slides: number }
    | { kind: "layout"; slides: number }
    | { kind: "group-text"; slides: number }
    | { kind: "table-style"; slides: number };
  expected: Partial<Inventory>;
  packageExpected?: Partial<Inventory>;
  media: { parts: number; bytes: number; logicalPixels: number };
  expectedDiagnostics?: { code: string; action: string }[];
  hiddenLayoutPageNumbers?: Record<number, string>;
}

export async function manifest(): Promise<Fixture[]> {
  const fixtures: Fixture[] = [];
  for (const file of ["manifest", "inheritance", "layout"]) {
    const manifest = JSON.parse(await readFile(new URL(`fixtures/${file}.json`, import.meta.url), "utf8"));
    fixtures.push(...manifest.fixtures);
  }
  if (!fixtures.length) throw new Error("評価資料のmanifestが空です");
  const ids = new Set<string>();
  for (const fixture of fixtures) {
    if (!/^[a-z0-9-]+$/.test(fixture.id) || ids.has(fixture.id) || !/^[0-9a-f]{64}$/.test(fixture.sha256))
      throw new Error("資料ID・ハッシュが不正です");
    ids.add(fixture.id);
  }
  return fixtures;
}

export function verifyBytes(fixture: Fixture, bytes: Uint8Array): void {
  if (hash(bytes) !== fixture.sha256) throw new Error(`資料のSHA-256が一致しません: ${fixture.id}`);
}

export async function generateFixture(source: Fixture["source"]): Promise<Uint8Array> {
  switch (source.kind) {
    case "generated":
      return await generate(source.config);
    case "inheritance":
      return await inheritanceCase(source.slides);
    case "layout":
      return await layoutCase(source.slides);
    case "table-style":
      return await tableStyleCase(source.slides);
    case "group-text":
      return await groupTextCase(source.slides);
  }
}

export function verifyInventory(fixture: Pick<Fixture, "id" | "expected">, inventory: Inventory): void {
  for (const [key, expected] of Object.entries(fixture.expected)) {
    if (JSON.stringify(inventory[key as keyof Inventory]) !== JSON.stringify(expected))
      throw new Error(`資料の期待値が一致しません: ${fixture.id}.${key}`);
  }
}
