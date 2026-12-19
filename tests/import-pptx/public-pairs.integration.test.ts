import { spawnSync } from "node:child_process";
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { expect, it, vi } from "vitest";
import { createEmptyDeck, createSlide } from "../../packages/extension-office/src/model.ts";
import { exportPptx } from "../fixtures/office-sdk.ts";
import { catalog, readAsset, selectExternal } from "./external.ts";
import { hash } from "./fixtures.ts";
import { publicPairPages, selectPublicPairPages } from "./public-pairs.ts";

// Runs the comparison command in a child process.
// It takes over a second in a full run, so give it room under concurrent load.
const HEAVY_TEST_TIMEOUT = 15_000;

async function fixture(show: string) {
  const deck = createEmptyDeck();
  deck.slides = [createSlide("one"), createSlide("hidden"), createSlide("three")];
  const files = unzipSync((await exportPptx(deck)).data);
  const path = "ppt/slides/slide2.xml";
  files[path] = strToU8(strFromU8(files[path]!).replace("<p:sld ", `<p:sld show="${show}" `));
  return { deck, bytes: zipSync(files) };
}

it.each(["0", "false"])("show=%sのスライドだけを除き、原本のページ順序を固定する", async (show) => {
  const { deck, bytes } = await fixture(show);
  const pages = publicPairPages(bytes, { slides: 3, hiddenSlides: [2], pages: 2 });
  expect(pages).toEqual([1, 3]);
  const selected = selectPublicPairPages(deck, pages);
  expect(selected.slides.map((s) => s.id)).toEqual(["one", "three"]);
  expect(selected.slides[1]).toBe(deck.slides[2]);
  expect(deck.slides).toHaveLength(3);
});

it("枚数や非表示位置が変わった資料を同じ参照へ割り当てない", async () => {
  const { bytes } = await fixture("0");
  for (const record of [
    { slides: 4, hiddenSlides: [2], pages: 3 },
    { slides: 3, hiddenSlides: [1], pages: 2 },
    { slides: 3, hiddenSlides: [2], pages: 3 },
  ])
    expect(() => publicPairPages(bytes, record)).toThrow(/一致しません/);
});

it("存在しないスライドを空の比較として成功させない", () => {
  expect(() => selectPublicPairPages(createEmptyDeck(), [1])).toThrow(/スライドがありません/);
});

it("原本のハッシュ不一致を失敗として保存し、以前の比較レポートを残さない", { timeout: HEAVY_TEST_TIMEOUT }, () => {
  const directory = mkdtempSync(join(tmpdir(), "ptica-public-pair-"));
  const output = join(directory, "output");
  const caseOutput = join(output, "hci-motivation");
  try {
    mkdirSync(caseOutput, { recursive: true });
    writeFileSync(join(directory, "hci-motivation.pptx"), "原本とは違う内容");
    writeFileSync(join(caseOutput, "report.json"), '{"passed":true}');
    writeFileSync(join(caseOutput, "report.html"), "以前の成功");
    const run = spawnSync(
      process.execPath,
      [
        fileURLToPath(new URL("external-check.ts", import.meta.url)),
        "--compare",
        "pdf",
        "--source",
        directory,
        "--out",
        output,
        "--id",
        "hci-motivation",
      ],
      { encoding: "utf8" },
    );
    expect(run.status).toBe(1);
    const result = JSON.parse(readFileSync(join(caseOutput, "result.json"), "utf8"));
    expect(result).toMatchObject({ imported: false, completed: false, passed: false, failedStage: "source" });
    expect(result.error).toContain("SHA-256 mismatch");
    expect(existsSync(join(caseOutput, "report.json"))).toBe(false);
    expect(existsSync(join(caseOutput, "report.html"))).toBe(false);
  } finally {
    rmSync(directory, { recursive: true, force: true });
  }
});

it("selects tiers independently of reference availability", async () => {
  const entries = await catalog();
  expect(selectExternal(entries, undefined, undefined, "import")).toEqual(entries.filter((e) => e.tier === "required"));
  const small = entries.find((e) => !e.publisher)!;
  expect(selectExternal(entries, undefined, small.id, "desktop")).toEqual([small]);
  expect(() => selectExternal(entries, undefined, small.id, "pdf")).toThrow("No matching");
  expect(() => selectExternal(entries, "sometimes", undefined, "import")).toThrow("--tier");
  expect(() => selectExternal(entries, "all", "unknown", "import")).toThrow("No matching");
});

it("checks downloads before caching and verifies cached bytes even with --fetch", async () => {
  const directory = mkdtempSync(join(tmpdir(), "ptica-catalog-"));
  const asset = { file: "case.pptx", url: "https://example.org/case.pptx", sha256: hash("original") };
  const request = vi.fn().mockResolvedValueOnce(new Response("wrong")).mockResolvedValueOnce(new Response("original"));
  vi.stubGlobal("fetch", request);
  try {
    await expect(readAsset(asset, directory, false)).rejects.toThrow("--fetch");
    await expect(readAsset(asset, directory, true)).rejects.toThrow("SHA-256");
    expect(existsSync(join(directory, asset.file))).toBe(false);
    await readAsset(asset, directory, true);
    expect((await readAsset(asset, directory, true)).toString()).toBe("original");
    writeFileSync(join(directory, asset.file), "changed");
    await expect(readAsset(asset, directory, true)).rejects.toThrow("SHA-256");
    expect(request).toHaveBeenCalledTimes(2);
  } finally {
    vi.unstubAllGlobals();
    rmSync(directory, { recursive: true, force: true });
  }
});
