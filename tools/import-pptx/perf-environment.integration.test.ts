import { mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { expect, it } from "vitest";
import { assertPerfEnvironment } from "./perf-environment.ts";

it("基準を明示した環境だけで判定し、未指定・不一致・欠落を成功にしない", async () => {
  const dir = await mkdtemp(join(tmpdir(), "cupptx-perf-"));
  try {
    const path = join(dir, "environment.json");
    const actual = { platform: "example", node: "test" };
    await expect(assertPerfEnvironment(undefined, "node", actual)).rejects.toThrow("--environment");
    await expect(assertPerfEnvironment(path, "node", actual)).rejects.toThrow();
    await writeFile(path, JSON.stringify({ node: { node: "test", platform: "example" } }));
    await expect(assertPerfEnvironment(path, "node", actual)).resolves.toBeUndefined();
    await expect(assertPerfEnvironment(path, "browser", actual)).rejects.toThrow("基準環境");
    await expect(assertPerfEnvironment(path, "node", { ...actual, node: "different" })).rejects.toThrow("基準環境");
    await writeFile(path, "null");
    await expect(assertPerfEnvironment(path, "node", actual)).rejects.toThrow("基準環境");
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});
