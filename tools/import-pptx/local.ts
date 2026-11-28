import { copyFile, mkdir, readFile } from "node:fs/promises";
import { resolve } from "node:path";
import { hash, ROOT } from "./fixtures.ts";

export interface LocalFixture {
  id: string;
  file: string;
  sha256: string;
  slides: number;
  reference: { file: string; sha256: string; kind: string } | null;
  scope: string;
}
export const LOCAL = resolve(ROOT, "out/import-pptx/local");
export async function localFixtures(): Promise<LocalFixture[]> {
  return JSON.parse(await readFile(new URL("fixtures/local.json", import.meta.url), "utf8")).fixtures;
}
export async function loadLocal(file: string, sha256: string): Promise<Uint8Array> {
  const bytes = await readFile(resolve(LOCAL, file));
  if (hash(bytes) !== sha256) throw new Error(`ローカル資料のハッシュが一致しません: ${file}`);
  return bytes;
}
export async function prepareLocal(source: string): Promise<void> {
  await mkdir(LOCAL, { recursive: true });
  for (const f of await localFixtures())
    for (const item of [{ file: f.file, sha256: f.sha256 }, ...(f.reference ? [f.reference] : [])]) {
      const bytes = await readFile(resolve(source, item.file));
      if (hash(bytes) !== item.sha256) throw new Error(`取得元のハッシュが一致しません: ${item.file}`);
      await copyFile(resolve(source, item.file), resolve(LOCAL, item.file));
    }
}
