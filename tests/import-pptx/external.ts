import { randomUUID } from "node:crypto";
import { mkdir, readFile, rename, rm, writeFile } from "node:fs/promises";
import { basename, resolve } from "node:path";
import { type Fixture, hash, ROOT } from "./fixtures.ts";

export interface Asset {
  file: string;
  url: string;
  sha256: string;
}
export interface ExternalDeck {
  id: string;
  title: string;
  tier: "required" | "optional";
  author: string;
  source: string;
  license: string;
  licenseUrl: string;
  slides: number;
  pptx: Asset;
  contract?: Pick<Fixture, "expected" | "media" | "expectedDiagnostics" | "hiddenLayoutPageNumbers" | "packageExpected">;
  publisher?: { pdf: Asset; hiddenSlides: number[]; pages: number; producer: string };
}
export const catalogPath = new URL("fixtures/external.json", import.meta.url);
export const externalCache = resolve(ROOT, "out/import-pptx/external");

export async function catalog(): Promise<ExternalDeck[]> {
  const { fixtures } = JSON.parse(await readFile(catalogPath, "utf8")) as { fixtures: ExternalDeck[] };
  const ids = new Set<string>(),
    files = new Set<string>();
  for (const entry of fixtures) {
    if (
      !/^[a-z0-9-]+$/.test(entry.id) ||
      ids.has(entry.id) ||
      !entry.pptx ||
      !entry.title ||
      !entry.author ||
      !entry.source ||
      !entry.license ||
      !entry.licenseUrl ||
      !["required", "optional"].includes(entry.tier) ||
      !Number.isInteger(entry.slides) ||
      entry.slides < 1
    )
      throw new Error(`Invalid catalog entry: ${entry.id}`);
    ids.add(entry.id);
    for (const [asset, extension] of [
      [entry.pptx, ".pptx"],
      [entry.publisher?.pdf, ".pdf"],
    ] as const) {
      if (!asset) continue;
      if (
        files.has(asset.file) ||
        basename(asset.file) !== asset.file ||
        !/^[\w.-]+$/.test(asset.file) ||
        !asset.file.endsWith(extension) ||
        !/^[a-f0-9]{64}$/.test(asset.sha256) ||
        new URL(asset.url).protocol !== "https:"
      )
        throw new Error(`Invalid catalog asset: ${asset.file}`);
      files.add(asset.file);
    }
    if (
      entry.publisher &&
      (!entry.publisher.pdf ||
        !entry.publisher.producer ||
        !Number.isInteger(entry.publisher.pages) ||
        entry.publisher.pages < 1 ||
        !Array.isArray(entry.publisher.hiddenSlides))
    )
      throw new Error(`Invalid publisher reference: ${entry.id}`);
  }
  return fixtures;
}

export function selectExternal(entries: ExternalDeck[], tier: string | undefined, id: string | undefined, comparison: string) {
  if (!["import", "desktop", "pdf"].includes(comparison)) throw new Error("Select --compare import, desktop or pdf.");
  if (tier && !["required", "optional", "all"].includes(tier)) throw new Error("Select --tier required, optional or all.");
  const selection = tier ?? (id || comparison === "pdf" ? "all" : "required");
  const selected = entries.filter(
    (e) => (!id || e.id === id) && (selection === "all" || selection === e.tier) && (comparison !== "pdf" || e.publisher),
  );
  if (!selected.length) throw new Error(`No matching PPTX for ${id ?? selection} with ${comparison} comparison.`);
  return selected;
}

export async function readAsset(asset: Asset, directory: string, allowFetch: boolean): Promise<Buffer> {
  const path = resolve(directory, asset.file);
  const check = (bytes: Buffer) => {
    if (hash(bytes) !== asset.sha256) throw new Error(`SHA-256 mismatch for ${asset.file}`);
    return bytes;
  };
  try {
    return check(await readFile(path));
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code !== "ENOENT") throw error;
  }
  if (!allowFetch) throw new Error(`Missing ${path}. Run the same selection with --fetch.`);
  const response = await fetch(asset.url, { signal: AbortSignal.timeout(90000) });
  if (!response.ok) throw new Error(`Cannot download ${asset.file}: HTTP ${response.status}`);
  const bytes = check(Buffer.from(await response.arrayBuffer()));
  await mkdir(directory, { recursive: true });
  const temporary = `${path}.${randomUUID()}.tmp`;
  try {
    await writeFile(temporary, bytes);
    await rename(temporary, path);
  } finally {
    await rm(temporary, { force: true });
  }
  return bytes;
}
