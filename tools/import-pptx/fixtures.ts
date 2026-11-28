import { createHash, randomUUID } from "node:crypto";
import { mkdir, readFile, rename, rm, writeFile } from "node:fs/promises";
import { resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { type GeneratedCase, generate } from "./generate.ts";
import { groupTextCase } from "./group-text-case.ts";
import { inheritanceCase } from "./inheritance-case.ts";
import { layoutCase } from "./layout-case.ts";
import type { Inventory } from "./probe.ts";
import { tableStyleCase } from "./table-style-case.ts";

export const ROOT = fileURLToPath(new URL("../../", import.meta.url));
export const DATA = resolve(ROOT, "out/import-pptx/fixtures");
export const hash = (data: Uint8Array | string) => createHash("sha256").update(data).digest("hex");

export interface Fixture {
  id: string;
  sha256: string;
  source:
    | { kind: "download"; url: string; license: string; usage: string }
    | { kind: "generated"; config: GeneratedCase }
    | { kind: "inheritance"; slides: number }
    | { kind: "layout"; slides: number }
    | { kind: "group-text"; slides: number }
    | { kind: "table-style"; slides: number };
  expected: Partial<Inventory>;
  packageExpected?: Partial<Inventory>;
  referencePdf: string | null;
  hiddenLayoutPageNumbers?: Record<number, string>;
  features: string[];
  media: { parts: number; bytes: number; logicalPixels: number };
  budget: { readMs: number; peakRssMiB: number };
}

export async function manifest(extra?: "inheritance" | "layout" | "all"): Promise<Fixture[]> {
  const value = JSON.parse(await readFile(new URL("fixtures/manifest.json", import.meta.url), "utf8")) as { fixtures: Fixture[] };
  if (extra === "inheritance" || extra === "all")
    value.fixtures.push(...JSON.parse(await readFile(new URL("fixtures/inheritance.json", import.meta.url), "utf8")).fixtures);
  if (extra === "layout" || extra === "all")
    value.fixtures.push(...JSON.parse(await readFile(new URL("fixtures/layout.json", import.meta.url), "utf8")).fixtures);
  if (!Array.isArray(value.fixtures) || value.fixtures.length === 0) throw new Error("評価資料のmanifestが空です");
  const ids = new Set<string>();
  for (const fixture of value.fixtures) {
    if (!/^[a-z0-9-]+$/.test(fixture.id) || ids.has(fixture.id) || !/^[0-9a-f]{64}$/.test(fixture.sha256))
      throw new Error("資料ID・ハッシュが不正です");
    ids.add(fixture.id);
  }
  return value.fixtures;
}

export function verifyBytes(fixture: Fixture, bytes: Uint8Array): void {
  if (hash(bytes) !== fixture.sha256) throw new Error(`資料のSHA-256が一致しません: ${fixture.id}`);
}

export async function load(fixture: Fixture): Promise<Uint8Array> {
  const bytes = await readFile(resolve(DATA, `${fixture.id}.pptx`)).catch(() => {
    throw new Error(`資料がありません: ${fixture.id}。pnpm import-pptx-prepare --fetch --inheritance --layout を実行してください`);
  });
  verifyBytes(fixture, bytes);
  return bytes;
}

export function generateFixture(source: Exclude<Fixture["source"], { kind: "download" }>): Uint8Array {
  switch (source.kind) {
    case "generated":
      return generate(source.config);
    case "inheritance":
      return inheritanceCase(source.slides);
    case "layout":
      return layoutCase(source.slides);
    case "table-style":
      return tableStyleCase(source.slides);
    case "group-text":
      return groupTextCase(source.slides);
  }
}

export async function prepare(fixtures: Fixture[], allowFetch: boolean): Promise<void> {
  await mkdir(DATA, { recursive: true });
  for (const fixture of fixtures) {
    const path = resolve(DATA, `${fixture.id}.pptx`);
    const existing = await readFile(path).catch(() => null);
    if (existing && hash(existing) === fixture.sha256) continue;
    if (existing && fixture.source.kind === "download") verifyBytes(fixture, existing);
    let bytes: Uint8Array;
    if (fixture.source.kind !== "download") bytes = generateFixture(fixture.source);
    else {
      if (!allowFetch) throw new Error(`外部資料の取得には --fetch が必要です: ${fixture.id}`);
      const response = await fetch(fixture.source.url, { signal: AbortSignal.timeout(30000) });
      if (!response.ok) throw new Error(`資料を取得できません: ${fixture.id} HTTP ${response.status}`);
      bytes = new Uint8Array(await response.arrayBuffer());
    }
    verifyBytes(fixture, bytes);
    const temp = `${path}.${randomUUID()}.tmp`;
    try {
      await writeFile(temp, bytes);
      await rename(temp, path);
    } finally {
      await rm(temp, { force: true });
    }
  }
}

export function verifyInventory(fixture: Fixture, inventory: Inventory): void {
  for (const [key, expected] of Object.entries(fixture.expected)) {
    if (JSON.stringify(inventory[key as keyof Inventory]) !== JSON.stringify(expected))
      throw new Error(`資料の期待値が一致しません: ${fixture.id}.${key}`);
  }
}
