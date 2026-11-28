import { existsSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { resolve } from "node:path";
import { PNG } from "pngjs";
import { assertSameSize } from "./compare.ts";
import { hash } from "./environment.ts";

export interface SnapshotInput {
  deckSha256: string;
  assetsSha256: string;
  environment: Record<string, unknown>;
  slideIds: string[];
}

interface Manifest extends SnapshotInput {
  formatVersion: 1;
  kind: "browser-snapshot";
  images: { file: string; sha256: string }[];
}

/** 同じブラウザ環境の回帰では、AAや色差を除外せずRGBAの全成分を比べる。 */
export function compareExactPixels(ours: PNG, reference: PNG) {
  assertSameSize([ours.width, ours.height], [reference.width, reference.height], "画像サイズ");
  const diff = new PNG({ width: ours.width, height: ours.height });
  let changed = 0;
  for (let i = 0; i < ours.data.length; i += 4) {
    const different = [0, 1, 2, 3].some((c) => ours.data[i + c] !== reference.data[i + c]);
    if (different) changed++;
    diff.data.set(different ? [255, 0, 0, 255] : [255, 255, 255, 255], i);
  }
  return { changedPixels: changed, passed: changed === 0, diff };
}

function canonical(value: unknown): string {
  if (Array.isArray(value)) return `[${value.map(canonical).join(",")}]`;
  if (value && typeof value === "object")
    return `{${Object.entries(value)
      .sort(([a], [b]) => a.localeCompare(b))
      .map(([k, v]) => `${JSON.stringify(k)}:${canonical(v)}`)
      .join(",")}}`;
  return JSON.stringify(value);
}

export function snapshotInputIssues(reference: SnapshotInput, ours: SnapshotInput): string[] {
  const issues: string[] = [];
  if (reference.deckSha256 !== ours.deckSha256 || reference.assetsSha256 !== ours.assetsSha256)
    issues.push("基準とテスト文書・アセットが異なります");
  if (canonical(reference.environment) !== canonical(ours.environment)) issues.push("基準と描画環境が異なるため回帰を判定できません");
  if (canonical(reference.slideIds) !== canonical(ours.slideIds)) issues.push("基準とスライドの数・順序・IDが異なります");
  return issues;
}

/** 基準の更新は明示的な別ディレクトリへの保存とレビューで行う。比較中には更新しない。 */
export function saveSnapshot(directory: string, input: SnapshotInput, pngs: Uint8Array[]) {
  if (existsSync(directory)) throw new Error("基準の保存先は未作成のディレクトリを指定してください");
  if (!pngs.length || pngs.length !== input.slideIds.length) throw new Error("基準画像とスライドの数が一致しません");
  for (const bytes of pngs) PNG.sync.read(Buffer.from(bytes));
  mkdirSync(directory, { recursive: true });
  const images = pngs.map((bytes, i) => {
    const file = `slide-${i + 1}.png`;
    writeFileSync(resolve(directory, file), bytes);
    return { file, sha256: hash(bytes) };
  });
  const manifest: Manifest = { formatVersion: 1, kind: "browser-snapshot", ...input, images };
  writeFileSync(resolve(directory, "manifest.json"), JSON.stringify(manifest, null, 2));
}

export function checkSnapshot(directory: string, input: SnapshotInput, pngs: Uint8Array[], output: string) {
  if (resolve(directory) === resolve(output)) throw new Error("比較結果は基準と別のディレクトリに保存してください");
  mkdirSync(output, { recursive: true });
  try {
    const manifest = JSON.parse(readFileSync(resolve(directory, "manifest.json"), "utf8")) as Manifest;
    if (manifest.formatVersion !== 1 || manifest.kind !== "browser-snapshot" || !Array.isArray(manifest.images))
      throw new Error("画像回帰の基準形式が不正です");
    const issues = snapshotInputIssues(manifest, input);
    if (manifest.images.length !== pngs.length || pngs.length !== input.slideIds.length || !pngs.length)
      issues.push("基準画像と現在のページ数が一致しません");
    if (issues.length) throw new Error(issues.join(" / "));
    const slides = pngs.map((bytes, i) => {
      const entry = manifest.images[i]!;
      if (entry.file !== `slide-${i + 1}.png`) throw new Error("基準画像のファイル名が不正です");
      const reference = readFileSync(resolve(directory, entry.file));
      if (hash(reference) !== entry.sha256) throw new Error(`基準画像のハッシュが一致しません: ${entry.file}`);
      const result = compareExactPixels(PNG.sync.read(Buffer.from(bytes)), PNG.sync.read(reference));
      writeFileSync(resolve(output, `ours-${i + 1}.png`), bytes);
      writeFileSync(resolve(output, `reference-${i + 1}.png`), reference);
      writeFileSync(resolve(output, `diff-${i + 1}.png`), PNG.sync.write(result.diff));
      return { slideId: input.slideIds[i], changedPixels: result.changedPixels, passed: result.passed };
    });
    const report = { kind: "browser-regression", passed: slides.every((s) => s.passed), input, slides };
    writeFileSync(resolve(output, "report.json"), JSON.stringify(report, null, 2));
    return report;
  } catch (error) {
    writeFileSync(
      resolve(output, "report.json"),
      JSON.stringify({ kind: "browser-regression", passed: false, issues: [String(error)] }, null, 2),
    );
    throw error;
  }
}
