import { extendFontCatalog, standardFontCatalog } from "@ptica/core/engine";
import { Window as HappyWindow } from "happy-dom";
import { describe, expect, it, vi } from "vitest";
import { getFontChoices, queryLocalFontFamilies } from "./fonts.ts";

function environment(available = ["Arial", "Meiryo", "NotoSansJP-Regular"]) {
  const win = new HappyWindow(),
    load = vi.fn(async (source: string) => {
      if (!available.some((name) => source.includes(`local("${name}")`))) throw new Error("未インストール");
    });
  Object.defineProperty(win.document, "fonts", { value: new Set(), configurable: true });
  Object.defineProperty(win, "FontFace", {
    configurable: true,
    value: class {
      readonly source: string;
      constructor(_family: string, source: string) {
        this.source = source;
      }
      load() {
        return load(this.source);
      }
    },
  });
  return { win, doc: win.document as unknown as Document, load };
}

it("ローカル名で候補を確認し、未インストールを利用可能と誤判定せず、結果を再利用する", async () => {
  const { doc, load } = environment();
  const first = await getFontChoices(doc, ["custom-missing"]);
  expect(first.find((font) => font.family === "メイリオ")?.status).toBe("available");
  expect(first.find((font) => font.family === "Noto Sans JP")?.status).toBe("available");
  expect(first.find((font) => font.family === "custom-missing")?.status).toBe("unavailable");
  expect(first.find((font) => font.family === "ヒラギノ角ゴシック")?.status).toBe("unavailable");
  const calls = load.mock.calls.length;
  await getFontChoices(doc, ["custom-missing"]);
  expect(load.mock.calls).toHaveLength(calls);
  expect(doc.fonts.size).toBe(0);
});

describe("端末のフォントの取得", () => {
  it("ファミリーごとに別名をまとめ、選択欄の確認では呼ばない", async () => {
    const { win, doc } = environment(["CompanyFont-Regular"]);
    const query = vi.fn(async () => [
      { family: "Company Font", fullName: "Company Font Regular", postscriptName: "CompanyFont-Regular" },
      { family: "Company Font", fullName: "Company Font Bold", postscriptName: "CompanyFont-Bold" },
      { family: " ", fullName: "", postscriptName: "" },
    ]);
    Object.defineProperty(win, "queryLocalFonts", { value: query });
    await getFontChoices(doc);
    expect(query).not.toHaveBeenCalled();
    const families = await queryLocalFontFamilies(win as unknown as Window);
    expect(families).toEqual([
      { family: "Company Font", aliases: ["Company Font Regular", "CompanyFont-Regular", "Company Font Bold", "CompanyFont-Bold"] },
    ]);
    // 足したフォントは別名で描画端末の確認を通り、一覧のフォントとして選べる。
    const catalog = extendFontCatalog(standardFontCatalog, families, { script: "latin", category: "sans" });
    expect((await getFontChoices(doc, [], { catalog })).find((font) => font.family === "Company Font")).toEqual({
      family: "Company Font",
      supported: true,
      group: "追加フォント",
      status: "available",
    });
  });
});

it("FontFace非対応を未確認として返し、読込済みWebフォントは一覧にあるときだけ候補にする", async () => {
  const { doc, win } = environment();
  Object.defineProperty(win, "FontFace", { value: undefined });
  Object.defineProperty(doc, "fonts", {
    value: new Set([
      { family: '"Web Brand Font"', status: "loaded" },
      { family: "Editor Icons", status: "loaded" },
    ]),
  });
  const catalog = await getFontChoices(doc, [], {
    catalog: [...standardFontCatalog, { family: "Web Brand Font", script: "latin", category: "sans", bundled: [] }],
  });
  expect(catalog.find((font) => font.family === "Arial")?.status).toBe("unknown");
  expect(catalog.find((font) => font.family === "Web Brand Font")).toEqual({
    family: "Web Brand Font",
    supported: true,
    group: "追加フォント",
    status: "available",
  });
  expect(catalog.some((font) => font.family === "Editor Icons")).toBe(false);
});
