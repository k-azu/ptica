import { describe, expect, it, vi } from "vitest";
import type { Deck } from "./drawing-view.ts";
import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
} from "./factory.ts";
import { checkFonts, documentFonts, extendFontCatalog, type FontCatalog, findCatalogFont, standardFontCatalog } from "./font-catalog.ts";
import { freezeSnapshot } from "./snapshot.ts";

const named = (value: string) => ({ kind: "name" as const, value });

function deckWith(...runs: { latin?: string; eastAsian?: string }[]): Deck {
  const deck = createEmptyDeck();
  const paragraph = createParagraph(
    runs.map((fonts, i) =>
      createTextRun(`文字${i}`, {
        fonts: {
          latin: fonts.latin ? named(fonts.latin) : { kind: "theme", value: "minor" },
          eastAsian: fonts.eastAsian ? named(fonts.eastAsian) : { kind: "theme", value: "minor" },
        },
      }),
    ),
  );
  deck.slides.push(createSlide("s1", [createTextBox("t1", createFrame(0, 0, 100, 100), createTextBody([paragraph]))]));
  return deck;
}

describe("対応フォントの一覧", () => {
  it("OSで異なるファミリー名・PostScript名・大文字小文字の違いを同じ項目として引く", () => {
    for (const name of ["游ゴシック", "Yu Gothic", "YuGothic", "游ゴシック体", "YuGothic-Regular", "yu gothic"])
      expect(findCatalogFont(standardFontCatalog, name)?.family).toBe("游ゴシック");
    expect(findCatalogFont(standardFontCatalog, "Meiryo")?.family).toBe("メイリオ");
    // UI用の書体は別の項目で、游ゴシックとは同一視しない。
    expect(findCatalogFont(standardFontCatalog, "Yu Gothic UI")?.family).toBe("Yu Gothic UI");
    expect(findCatalogFont(standardFontCatalog, "Company Font")).toBeUndefined();
  });

  it("項目の名前と別名が一覧の中で重複しない", () => {
    const names = standardFontCatalog.flatMap((font) => [font.family, ...(font.aliases ?? [])].map((n) => n.toLowerCase()));
    expect(new Set(names).size).toBe(names.length);
  });

  it("既定のテーマのフォントは一覧に含まれる", () => {
    const { major, minor } = createEmptyDeck().theme.fonts;
    for (const name of [major.latin, major.eastAsian, minor.latin, minor.eastAsian])
      expect(findCatalogFont(standardFontCatalog, name), name).toBeDefined();
  });
});

describe("フォントの診断", () => {
  it("WindowsとmacOSの両方に標準で入るフォントだけなら診断しない", () => {
    expect(checkFonts(deckWith({ latin: "Arial", eastAsian: "游ゴシック" }), { targets: ["windows", "macos"] })).toEqual([]);
    // Office付属のフォントはどちらの環境でも使える。
    expect(checkFonts(deckWith({ latin: "Calibri" }))).toEqual([]);
  });

  it("一覧にないフォントと、標準で入っていない環境があるフォントを別の診断にする", () => {
    const deck = deckWith({ latin: "Company Font", eastAsian: "メイリオ" }, { eastAsian: "Noto Sans JP" });
    expect(checkFonts(deck)).toEqual([
      expect.objectContaining({
        severity: "warning",
        code: "font-not-in-catalog",
        font: "Company Font",
        path: ["slides", 0, "elements", 0, "text", "paragraphs", 0, "inlines", 0, "style", "fonts", "latin"],
      }),
      expect.objectContaining({ code: "font-not-bundled", font: "メイリオ", targets: ["macos"] }),
      expect.objectContaining({ code: "font-not-bundled", font: "Noto Sans JP", targets: ["windows", "macos"] }),
    ]);
  });

  it("想定する環境を絞ると、その環境に入っているフォントは診断しない", () => {
    expect(checkFonts(deckWith({ eastAsian: "メイリオ" }), { targets: ["windows"] })).toEqual([]);
  });

  it("ホストの一覧に無いフォントは、標準の一覧にあっても一覧外とする", () => {
    const catalog: FontCatalog = standardFontCatalog.filter((font) => font.family !== "Arial");
    expect(checkFonts(deckWith({ latin: "Arial" }), { catalog }).map((d) => d.code)).toEqual(["font-not-in-catalog"]);
  });

  it("同じフォントは最初に現れる場所の1件にまとめ、文書を変えない", () => {
    const deck = deckWith({ latin: "Company Font" }, { latin: "Company Font" }, { eastAsian: "Company Font" });
    const before = structuredClone(deck);
    expect(checkFonts(deck).filter((d) => d.font === "Company Font")).toHaveLength(1);
    expect(deck).toEqual(before);
  });

  it("テーマ・マスター・グループ・箇条書きのフォントを調べ、利用側の値は見ない", () => {
    const deck = createEmptyDeck();
    deck.theme.fonts.major.latin = "Theme Font";
    const body = createTextBody([
      createParagraph([createTextRun("項目")], {
        bullet: { kind: "char", char: "•", font: named("Bullet Font"), size: 100000 },
      }),
    ]);
    deck.slides.push(createSlide("s1", [createGroup("g1", [createTextBox("t1", createFrame(0, 0, 10, 10), body)])]));
    deck.slides[0]!.metadata = { font: { kind: "name", value: "Metadata Font" } };
    expect([...documentFonts(deck).entries()]).toEqual(
      expect.arrayContaining([
        ["Theme Font", ["theme", "fonts", "major", "latin"]],
        ["Bullet Font", ["slides", 0, "elements", 0, "children", 0, "text", "paragraphs", 0, "bullet", "font"]],
      ]),
    );
    expect(documentFonts(deck).has("Metadata Font")).toBe(false);
  });
});

describe("fonts of a new version", () => {
  const slideWith = (id: string, font: string) =>
    createSlide(id, [
      createTextBox(
        `${id}t`,
        createFrame(0, 0, 100, 100),
        createTextBody([
          createParagraph([createTextRun("text", { fonts: { latin: named(font), eastAsian: { kind: "theme", value: "minor" } } })]),
        ]),
      ),
    ]);
  const frozenDeck = (count: number) => {
    const deck = createEmptyDeck();
    for (let i = 0; i < count; i++) deck.slides.push(slideWith(`s${i}`, `Font ${i % 3}`));
    return freezeSnapshot(deck);
  };
  /** The calls of Object.entries, which reads each object of a slide whose fonts are found. */
  const reads = (deck: Deck) => {
    const entries = vi.spyOn(Object, "entries");
    try {
      documentFonts(deck);
      return entries.mock.calls.length;
    } finally {
      entries.mockRestore();
    }
  };

  it("reads only the slides that changed since an earlier version was checked", () => {
    const counts = [2, 100].map((count) => {
      const deck = frozenDeck(count);
      documentFonts(deck);
      return reads({ ...deck, slides: deck.slides.with(1, freezeSnapshot(slideWith("s1", "Changed Font"))) });
    });
    expect(counts[0]).toBeGreaterThan(0);
    expect(counts[1]).toBe(counts[0]);
  });

  it("reports the fonts of unchanged slides at their place in the new version", () => {
    const deck = frozenDeck(3);
    documentFonts(deck);
    const next = { ...deck, slides: [freezeSnapshot(slideWith("new", "New Font")), deck.slides[0]!, deck.slides[2]!] };
    const path = ["elements", 0, "text", "paragraphs", 0, "inlines", 0, "style", "fonts", "latin"];
    expect(documentFonts(deck).get("Font 0")).toEqual(["slides", 0, ...path]);
    const fonts = documentFonts(next);
    expect([fonts.get("New Font"), fonts.get("Font 0"), fonts.get("Font 2")]).toEqual([
      ["slides", 0, ...path],
      ["slides", 1, ...path],
      ["slides", 2, ...path],
    ]);
    expect(fonts.has("Font 1")).toBe(false);
  });
});

describe("一覧への追加", () => {
  it("一覧に無い名前だけを、ホストが決めた分類で足す", () => {
    const catalog = extendFontCatalog(standardFontCatalog, [" Company Font ", "Meiryo", "Yu Gothic", "Company Font", ""], {
      script: "eastAsian",
      category: "sans",
    });
    expect(catalog.slice(0, standardFontCatalog.length)).toEqual(standardFontCatalog);
    expect(catalog.slice(standardFontCatalog.length)).toEqual([
      { family: "Company Font", script: "eastAsian", category: "sans", bundled: [] },
    ]);
    // 足したフォントは一覧に入るが、標準の環境には無いので置き換わりの診断は残る。
    expect(checkFonts(deckWith({ latin: "Company Font" }), { catalog }).map((d) => d.code)).toEqual(["font-not-bundled"]);
  });

  it("別名（フルネーム・PostScript名）を持たせて足す", () => {
    const catalog = extendFontCatalog(
      standardFontCatalog,
      [{ family: "Company Font", aliases: ["Company Font Regular", "CompanyFont-Regular", "Company Font", " "] }],
      { script: "latin", category: "serif", bundled: ["windows"] },
    );
    expect(catalog.at(-1)).toEqual({
      family: "Company Font",
      aliases: ["Company Font Regular", "CompanyFont-Regular"],
      script: "latin",
      category: "serif",
      bundled: ["windows"],
    });
    expect(findCatalogFont(catalog, "CompanyFont-Regular")?.family).toBe("Company Font");
  });

  it("足すものが無ければ元の一覧をそのまま返す", () => {
    expect(extendFontCatalog(standardFontCatalog, ["Arial", "メイリオ"], { script: "latin", category: "sans" })).toBe(standardFontCatalog);
  });
});
