import { readFile } from "node:fs/promises";
import { isDeepStrictEqual } from "node:util";

export async function assertPerfEnvironment(path: string | undefined, runtime: string, actual: unknown): Promise<void> {
  if (!path) throw new Error("--assertには--environmentでGit管理外の基準環境JSONを指定してください");
  const reference = JSON.parse(await readFile(path, "utf8"));
  if (!isDeepStrictEqual(reference?.[runtime], actual)) throw new Error("基準環境と異なるため絶対時間を合否判定できません");
}
