import { resolve } from "node:path";
import { describe, expect, it } from "vitest";
import { POWERPOINT_UNAVAILABLE, parsePowerPointReference, powerShellFailure } from "./powerpoint.ts";

describe("PowerPointを使えない環境の報告", () => {
  it("PowerShellのない環境では必要な環境を示す", () => {
    expect(powerShellFailure(Object.assign(new Error("spawnSync powershell.exe ENOENT"), { code: "ENOENT" }))).toContain(
      "Windows版PowerPointのある環境",
    );
  });
  it("COMを起動できない環境を他の失敗と区別する", () => {
    expect(powerShellFailure(Object.assign(new Error("Command failed"), { status: POWERPOINT_UNAVAILABLE }))).toBe(
      "PowerPointをCOMで起動できません。Windows版PowerPointのある環境（WindowsかWSL）で実行してください",
    );
    expect(powerShellFailure(Object.assign(new Error("Command failed"), { status: 1 }))).toContain("PowerShellの実行に失敗しました");
  });
  it("応答しないPowerPointを自動で再試行しない", () => {
    expect(powerShellFailure(Object.assign(new Error("timeout"), { code: "ETIMEDOUT" }))).toContain("自動では再試行しません");
  });
});

const directory = resolve("out/powerpoint-reference");
const output = (overrides: Record<string, unknown> = {}) => ({
  kind: "powerpoint-slide-export-png",
  pptxSha256: "a".repeat(64),
  powerpoint: "16.0",
  width: 1280,
  height: 720,
  pdf: "slides.pdf",
  slides: [
    { page: 1, file: "slide-1.png", shapes: [] },
    { page: 2, file: "slide-2.png", shapes: [] },
  ],
  ...overrides,
});

describe("PowerPointの出力の読み込み", () => {
  it("直接PNGとPDFをスライド順に返す", () => {
    const reference = parsePowerPointReference(output(), directory, () => true);
    expect(reference.pngs).toEqual([resolve(directory, "slide-1.png"), resolve(directory, "slide-2.png")]);
    expect(reference.pdf).toBe(resolve(directory, "slides.pdf"));
    expect([reference.width, reference.height, reference.pptxSha256]).toEqual([1280, 720, "a".repeat(64)]);
  });
  it("PDFのない旧形式の出力を拒否し、文字位置の比較を欠かさない", () => {
    const { pdf: _, ...old } = output();
    expect(() => parsePowerPointReference(old, directory, () => true)).toThrow("PDF出力がありません");
  });
  it("欠けたファイルを比較前に報告する", () => {
    const missing = resolve(directory, "slide-2.png");
    expect(() => parsePowerPointReference(output(), directory, (path) => path !== missing)).toThrow(missing);
  });
  it("スライドの順序が崩れた出力を別のスライドと比べない", () => {
    const slides = [
      { page: 2, file: "slide-2.png" },
      { page: 1, file: "slide-1.png" },
    ];
    expect(() => parsePowerPointReference(output({ slides }), directory, () => true)).toThrow("順序");
  });
  it("比較元PPTXを確かめられない出力を拒否する", () => {
    expect(() => parsePowerPointReference(output({ powerpoint: undefined }), directory, () => true)).toThrow("PowerPoint version");
    expect(() => parsePowerPointReference(output({ pptxSha256: undefined }), directory, () => true)).toThrow("ハッシュ");
    expect(() => parsePowerPointReference(output({ kind: "other" }), directory, () => true)).toThrow("直接PNG");
  });
});
