// 公開の資料集をまとめて取り込み、資料ごとの結果（成功か、どのエラーか）と診断の件数を、固定した基準と比べる。
//
// usage:
//   pnpm import-pptx-corpus-check --fetch     資料を取得して照合する（out/import-pptx/corpus/ に保存。Gitには含めない）
//   pnpm import-pptx-corpus-check             取得済みの資料で照合する
//   pnpm import-pptx-corpus-check --update    結果を基準として書き出す（変更はレビューしてからコミットする）
//   pnpm import-pptx-corpus-check --freeze    資料の一覧（パス・SHA-256）を固定し直す（取得元のコミットを変えたときだけ）
//
// 資料は Open XML SDK の試験資料（MIT）を固定したコミットから取得する。暗号化・Strict形式など、
// 意図的に特殊な資料も含むので、合否は「基準と同じ結果か」で判定する。成功だった資料の失敗、
// エラーの種類の変化、決定性の崩れを退行とする。成功への変化や診断の減少は改善として表示する。
import { mkdir, readFile, rename, writeFile } from "node:fs/promises";
import { dirname, resolve } from "node:path";
import { parseArgs } from "node:util";
import { importPptx, PptxImportError } from "../../packages/extension-office/src/pptx.ts";
import { compareCorpus, type Outcome } from "./corpus-baseline.ts";
import { hash, ROOT } from "./fixtures.ts";

const COMMIT = "431ab05cf160248cc3885a4a766026d4f8243792";
const REPOSITORY = "dotnet/Open-XML-SDK";
const MANIFEST = resolve(ROOT, "tests/import-pptx/fixtures/openxml-corpus.json");
const BASELINE = resolve(ROOT, "tests/import-pptx/fixtures/openxml-corpus-baseline.json");
const DATA = resolve(ROOT, "out/import-pptx/corpus/openxml");

interface Entry {
  path: string;
  sha256: string;
}

const { values } = parseArgs({ options: { fetch: { type: "boolean" }, update: { type: "boolean" }, freeze: { type: "boolean" } } });
const local = (entry: Entry) => resolve(DATA, entry.path.replaceAll("/", "__"));
const raw = (path: string) => `https://raw.githubusercontent.com/${REPOSITORY}/${COMMIT}/${path}`;

async function download(path: string): Promise<Uint8Array> {
  const response = await fetch(raw(path), { signal: AbortSignal.timeout(60_000) });
  if (!response.ok) throw new Error(`資料を取得できません: ${path} HTTP ${response.status}`);
  return new Uint8Array(await response.arrayBuffer());
}

async function freeze(): Promise<Entry[]> {
  const response = await fetch(`https://api.github.com/repos/${REPOSITORY}/git/trees/${COMMIT}?recursive=1`, {
    signal: AbortSignal.timeout(60_000),
  });
  if (!response.ok) throw new Error(`資料の一覧を取得できません: HTTP ${response.status}`);
  const tree = (await response.json()) as { tree: { path: string; type: string }[]; truncated: boolean };
  if (tree.truncated) throw new Error("資料の一覧が途中で切れています");
  const paths = tree.tree.filter((t) => t.type === "blob" && /\.pptx$/i.test(t.path)).map((t) => t.path);
  const entries: Entry[] = [];
  for (const path of paths) entries.push({ path, sha256: hash(await download(path)) });
  // 名前ではなくSHA-256の順に並べる。取得元の命名に依存しない決定的な順序にする。
  entries.sort((a, b) => (a.sha256 < b.sha256 ? -1 : a.sha256 > b.sha256 ? 1 : a.path.localeCompare(b.path)));
  await writeFile(
    MANIFEST,
    `${JSON.stringify({ source: `https://github.com/${REPOSITORY}/tree/${COMMIT}`, license: raw("LICENSE"), entries }, null, 2)}\n`,
  );
  return entries;
}

async function load(entry: Entry, allowFetch: boolean): Promise<Uint8Array> {
  const path = local(entry);
  let bytes = await readFile(path).catch(() => undefined);
  if (!bytes) {
    if (!allowFetch) throw new Error(`資料がありません: ${entry.path}。--fetch を付けて実行してください`);
    bytes = Buffer.from(await download(entry.path));
    await mkdir(dirname(path), { recursive: true });
    await writeFile(`${path}.tmp`, bytes);
    await rename(`${path}.tmp`, path);
  }
  if (hash(bytes) !== entry.sha256) throw new Error(`資料のSHA-256が一致しません: ${entry.path}`);
  return new Uint8Array(bytes);
}

function run(bytes: Uint8Array): Outcome {
  try {
    const result = importPptx(bytes);
    const diagnostics: Record<string, number> = {};
    for (const d of result.diagnostics) diagnostics[d.code] = (diagnostics[d.code] ?? 0) + (d.count ?? 1);
    const count = (elements: { type: string; children?: unknown[] }[]): number =>
      elements.reduce((n, e) => n + 1 + (e.type === "group" ? count(e.children as typeof elements) : 0), 0);
    // 決定性: 同じ入力を2回取り込み、文書のJSONが同じであることを確かめる。
    const json = JSON.stringify(result.deck);
    if (JSON.stringify(importPptx(bytes).deck) !== json) return { result: "nondeterministic" };
    return {
      result: "ok",
      slides: result.deck.slides.length,
      elements: result.deck.slides.reduce((n, s) => n + count(s.elements), 0),
      diagnostics: Object.fromEntries(Object.entries(diagnostics).sort(([a], [b]) => a.localeCompare(b))),
      content: hash(json),
    };
  } catch (error) {
    if (error instanceof PptxImportError) return { result: error.code };
    console.error(error);
    return { result: "crash" };
  }
}

const entries = values.freeze ? await freeze() : (JSON.parse(await readFile(MANIFEST, "utf8")) as { entries: Entry[] }).entries;
const outcomes: Record<string, Outcome> = {};
for (const entry of entries) outcomes[entry.sha256] = { ...run(await load(entry, !!values.fetch || !!values.freeze)) };

const total = entries.length;
const tally = (key: (o: Outcome) => string) =>
  Object.entries(
    Object.values(outcomes).reduce<Record<string, number>>((m, o) => {
      m[key(o)] = (m[key(o)] ?? 0) + 1;
      return m;
    }, {}),
  ).sort(([, a], [, b]) => b - a);
console.log(`Checked ${total} corpus paths (${Object.keys(outcomes).length} distinct PPTX files).`);
for (const [result, n] of tally((o) => o.result)) console.log(`  ${result.padEnd(28)} ${n}`);
const diagnostics: Record<string, number> = {};
for (const o of Object.values(outcomes))
  for (const [code, n] of Object.entries(o.diagnostics ?? {})) diagnostics[code] = (diagnostics[code] ?? 0) + n;
console.log("診断（成功した資料の合計、上位15件）:");
for (const [code, n] of Object.entries(diagnostics)
  .sort(([, a], [, b]) => b - a)
  .slice(0, 15))
  console.log(`  ${code.padEnd(36)} ${n}`);

if (values.update || values.freeze) {
  if (!entries.length || Object.values(outcomes).some((o) => o.result === "crash" || o.result === "nondeterministic"))
    throw new Error("Refusing to record an empty or failed import run as the baseline.");
  await writeFile(BASELINE, `${JSON.stringify(outcomes, null, 2)}\n`);
  console.log(`基準を書き出しました: ${BASELINE}（差分をレビューしてからコミットする）`);
  process.exit(0);
}

const baseline = JSON.parse(await readFile(BASELINE, "utf8")) as Record<string, Outcome>;
const name = (sha: string) =>
  entries
    .find((e) => e.sha256 === sha)
    ?.path.split("/")
    .pop() ?? sha;
const { failures, improvements } = compareCorpus(baseline, outcomes, name);
for (const entry of improvements) console.log(`Improvement: ${entry}`);
for (const entry of failures) console.error(`Regression: ${entry}`);
console.log(`Reviewed importer baseline: ${failures.length} regressions.`);
process.exitCode = failures.length ? 1 : 0;
