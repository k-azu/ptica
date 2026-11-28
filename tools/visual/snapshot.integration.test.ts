import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { PNG } from "pngjs";
import { describe, expect, it } from "vitest";
import { checkSnapshot, compareExactPixels, type SnapshotInput, saveSnapshot, snapshotInputIssues } from "./snapshot.ts";

const input: SnapshotInput = {
  deckSha256: "deck",
  assetsSha256: "images",
  environment: { chromium: "1", fonts: ["sha256"], width: 1280, deviceScaleFactor: 1 },
  slideIds: ["s"],
};
const png = () => {
  const p = new PNG({ width: 10, height: 10 });
  p.data.fill(255);
  return p;
};

describe("同じ描画環境の画像回帰", () => {
  it("輪郭の微小な濃度差とアルファ差も除外せず検出する", () => {
    const reference = png();
    const ours = png();
    expect(compareExactPixels(ours, reference).passed).toBe(true);
    ours.data[0] = 254;
    ours.data[7] = 254;
    expect(compareExactPixels(ours, reference).changedPixels).toBe(2);
  });
  it("環境・フォント・テスト入力の違いを描画の回帰と混同しない", () => {
    expect(snapshotInputIssues(input, structuredClone(input))).toEqual([]);
    for (const changed of [
      { ...input, environment: { ...input.environment, chromium: "2" } },
      { ...input, environment: { ...input.environment, fonts: ["different"] } },
      { ...input, assetsSha256: "different" },
      { ...input, deckSha256: "different" },
      { ...input, slideIds: [] },
    ])
      expect(snapshotInputIssues(input, changed).length).toBeGreaterThan(0);
  });
  it("失敗しても基準を更新せず、既存基準の上書き・改変を拒否する", () => {
    const root = mkdtempSync(join(tmpdir(), "cupptx-snapshot-"));
    const baseline = join(root, "baseline");
    const output = join(root, "result");
    try {
      const bytes = PNG.sync.write(png());
      saveSnapshot(baseline, input, [bytes]);
      expect(checkSnapshot(baseline, input, [bytes], output).passed).toBe(true);
      const changed = png();
      changed.data[0] = 0;
      expect(checkSnapshot(baseline, input, [PNG.sync.write(changed)], output).passed).toBe(false);
      expect(readFileSync(join(baseline, "slide-1.png"))).toEqual(bytes);
      expect(() => saveSnapshot(baseline, input, [bytes])).toThrow();
      expect(() => checkSnapshot(baseline, input, [bytes], baseline)).toThrow();
      writeFileSync(join(baseline, "slide-1.png"), PNG.sync.write(changed));
      expect(() => checkSnapshot(baseline, input, [bytes], output)).toThrow("ハッシュ");
      expect(JSON.parse(readFileSync(join(output, "report.json"), "utf8")).passed).toBe(false);
    } finally {
      rmSync(root, { recursive: true, force: true });
    }
  });
});
