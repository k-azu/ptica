import { getFontChoices, queryLocalFontFamilies } from "@ptica/canvas";
import { extendFontCatalog, standardFontCatalog } from "@ptica/core/engine";
import { createEmptyDeck, createParagraph, createTextBody, createTextStyle } from "@ptica/extension-office/model";
import { Window as HappyWindow } from "happy-dom";
import { describe, expect, it, vi } from "vitest";
import { fontPicker } from "./font-picker.ts";
import { characterFields, paragraphFields, type TextFields } from "./text-properties.ts";
import { themeFontFields } from "./theme-properties.ts";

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

it("reports that an unsupported browser cannot list local fonts, and adds no button to the picker", async () => {
  const { win, doc } = environment();
  await expect(queryLocalFontFamilies(win as unknown as Window)).rejects.toThrow("This browser cannot list local fonts");
  const select = fontPicker(doc, "Existing Custom Font");
  doc.body.append(select);
  await loaded(select);
  expect(select.value).toBe("Existing Custom Font");
  expect(doc.querySelector("button")).toBeNull();
});

const named = (value: string) => ({ kind: "name", value }) as const;
/** The offered fonts by the names of their groups. */
const groups = (select: HTMLSelectElement) =>
  Object.fromEntries(
    [...select.querySelectorAll("optgroup")].map(({ label, children }) => [label, [...children].map((o) => o.textContent)]),
  );
const loaded = (select: HTMLSelectElement) => vi.waitFor(() => expect(select.getAttribute("aria-busy")).toBe("false"));

const plainText = (apply: TextFields["apply"]): TextFields => ({
  format: () => ({ style: createTextStyle(), paragraph: createParagraph([]), body: createTextBody([]) }),
  mixed: new Set(),
  theme: createEmptyDeck().theme,
  splitFonts: false,
  onSplitFonts: () => {},
  apply,
});

describe("the font fields of the panel", () => {
  it("changes nothing when the fonts of the device arrive, and applies the one that the person chooses", async () => {
    const { doc, win } = environment(),
      apply = vi.fn();
    characterFields(doc.body, { ...plainText(apply), splitFonts: true });
    const field = doc.querySelector<HTMLSelectElement>('[aria-label="日本語フォント"]')!;
    expect(field.tagName).toBe("SELECT");
    await vi.waitFor(() => expect(field.getAttribute("aria-busy")).toBe("false"));
    expect(apply).not.toHaveBeenCalled();
    field.value = "Noto Sans JP";
    field.dispatchEvent(new win.Event("change", { bubbles: true }) as unknown as Event);
    expect(apply).toHaveBeenCalledWith({ fonts: { eastAsian: { kind: "name", value: "Noto Sans JP" } } }, {});
  });
  it("changes one font of the theme and keeps the others", async () => {
    const { doc, win } = environment(),
      theme = createEmptyDeck().theme,
      apply = vi.fn();
    themeFontFields(doc.body, theme, (edit) => apply(edit(theme)));
    const fields = doc.querySelectorAll<HTMLSelectElement>("select[data-ptica-font]");
    expect(fields).toHaveLength(4);
    const field = doc.querySelector<HTMLSelectElement>('[aria-label="本文 日本語フォント"]')!;
    await vi.waitFor(() => expect(field.getAttribute("aria-busy")).toBe("false"));
    field.value = "Noto Sans JP";
    field.dispatchEvent(new win.Event("change", { bubbles: true }) as unknown as Event);
    expect(apply).toHaveBeenCalledWith({ ...theme, fonts: { ...theme.fonts, minor: { ...theme.fonts.minor, eastAsian: "Noto Sans JP" } } });
  });
});

it.each(["Yu Gothic", "YuGothic", "游ゴシック体"])(
  "finds %s, offers the one name of the catalog for it, and keeps the name of the text",
  async (family) => {
    const { doc } = environment([family]);
    const catalog = await getFontChoices(doc);
    expect(catalog.filter((f) => ["游ゴシック", "YuGothic", "Yu Gothic", "游ゴシック体"].includes(f.family))).toEqual([
      { family: "游ゴシック", supported: true, script: "eastAsian", status: "available" },
    ]);
    // The font for user interfaces is another one, so finding 游ゴシック does not make it available.
    expect(catalog.find((f) => f.family === "Yu Gothic UI")?.status).toBe("unavailable");
    const select = fontPicker(doc, family);
    doc.body.append(select);
    await loaded(select);
    expect(select.value).toBe(family);
    expect(select.selectedOptions[0]).toMatchObject({ disabled: false, textContent: family });
    expect(groups(select)).toMatchObject({ 使っているもの: [family], 日本語: ["游ゴシック"] });
  },
);

it("aligns the text while the field of its size holds a wrong value", () => {
  const { doc } = environment();
  const apply = vi.fn();
  characterFields(doc.body, plainText(apply));
  paragraphFields(doc.body, plainText(apply), { images: [], imageUrl: () => undefined, importImage: vi.fn(), changeLevel: vi.fn() });
  const size = doc.querySelector<HTMLInputElement>('[aria-label="文字の大きさ(pt)"]')!;
  size.value = "0";
  size.dispatchEvent(new doc.defaultView!.Event("change", { bubbles: true }));
  expect(apply).not.toHaveBeenCalled();
  doc.querySelector<HTMLButtonElement>('[aria-label="横揃え"] [role="radio"][aria-label="中央揃え"]')!.click();
  expect(apply).toHaveBeenLastCalledWith({}, { align: "center" }, undefined);
  expect(doc.querySelector('[role="radio"][aria-label="中央揃え"]')!.getAttribute("aria-checked")).toBe("true");
});

describe("the fonts to choose from", () => {
  it("lists the fonts of the theme, those in use, and the Japanese and Latin ones of this computer, each once in its own face", async () => {
    const { doc } = environment();
    const { fonts } = createEmptyDeck().theme;
    const theme = { fonts: { ...fonts, major: { latin: "Arial", eastAsian: "メイリオ" } }, script: "eastAsian" } as const;
    const select = fontPicker(doc, "Courier New", { used: () => ["メイリオ", "Noto Sans JP", "Courier New"] }, { theme });
    doc.body.append(select);
    await loaded(select);
    const shown = groups(select);
    expect(Object.keys(shown)).toEqual(["文書のフォント", "使っているもの", "日本語", "欧文"]);
    expect(shown).toMatchObject({
      文書のフォント: ["見出し（メイリオ）", `本文（${fonts.minor.eastAsian}）`],
      使っているもの: ["Noto Sans JP", "Courier New（この PC にない）"],
    });
    expect(select.value).toBe("Courier New");
    const face = (value: string) => [...select.options].find((option) => option.value === value)!.style.fontFamily;
    expect(face("Noto Sans JP")).toContain("Noto Sans JP");
    expect(face("Courier New")).toBe("");
  });

  it("follows a font of the theme by its role, for each script and for both", async () => {
    const { doc, win } = environment();
    const apply = vi.fn();
    characterFields(doc.body, plainText(apply));
    const field = doc.querySelector<HTMLSelectElement>('[aria-label="フォント"]')!;
    expect([field.value, field.selectedOptions[0]!.textContent]).toEqual([
      "+minor",
      `本文（${createEmptyDeck().theme.fonts.minor.eastAsian}）`,
    ]);
    field.value = "+major";
    field.dispatchEvent(new win.Event("change", { bubbles: true }) as unknown as Event);
    const major = { kind: "theme", value: "major" };
    expect(apply).toHaveBeenCalledWith({ fonts: { latin: major, eastAsian: major } }, {});
  });

  it("names both fonts while they differ, and takes one for both again", () => {
    const { doc } = environment();
    const apply = vi.fn();
    const onSplitFonts = vi.fn();
    const style = createTextStyle({ fonts: { eastAsian: named("メイリオ"), latin: named("Arial") } });
    const text = { ...plainText(apply), onSplitFonts, format: () => ({ style, paragraph: createParagraph([]), body: createTextBody([]) }) };
    characterFields(doc.body, text);
    const field = doc.querySelector<HTMLSelectElement>('[aria-label="フォント"]')!;
    expect(field.selectedOptions[0]).toMatchObject({ textContent: "メイリオ／Arial", disabled: true });
    expect(doc.querySelector<HTMLSelectElement>('[aria-label="欧文フォント"]')!.value).toBe("Arial");
    const split = doc.querySelector<HTMLInputElement>('[aria-label="日本語と欧文を分ける"]')!;
    expect(split.checked).toBe(true);
    split.click();
    expect(onSplitFonts).toHaveBeenCalledWith(false);
    expect(apply).toHaveBeenCalledWith({ fonts: { latin: named("メイリオ") } }, {});
  });

  it("offers only the fonts of the catalog of the host, and tells of one outside it", async () => {
    const { doc } = environment();
    const select = fontPicker(doc, "Arial", {
      catalog: standardFontCatalog.filter((font) => ["メイリオ", "Noto Sans JP"].includes(font.family)),
    });
    doc.body.append(select);
    await loaded(select);
    expect([...select.options].map((o) => o.textContent)).toEqual(["Arial", "メイリオ", "Noto Sans JP"]);
    expect(select.selectedOptions[0]).toMatchObject({ value: "Arial", disabled: false });
    expect(select.selectedOptions[0]!.title).toContain("対応フォントの一覧にない");
  });

  it("keeps the catalog of each editor of a document apart, also when a field is drawn again", async () => {
    const { doc } = environment(["Arial", "Courier New"]);
    const a = { catalog: standardFontCatalog.filter((f) => f.family === "Arial") };
    const b = { catalog: standardFontCatalog.filter((f) => f.family === "Courier New") };
    const first = fontPicker(doc, "Arial", a);
    const second = fontPicker(doc, "Courier New", b);
    const recreated = fontPicker(doc, "Arial", a);
    doc.body.append(first, second, recreated);
    await loaded(recreated);
    expect([first, second, recreated].map((select) => [...select.options].map((o) => o.value))).toEqual([
      ["Arial"],
      ["Courier New"],
      ["Arial"],
    ]);
  });

  it("offers a font that the host adds in the field that got its catalog alone", async () => {
    const { doc } = environment(["Arial", "CompanyFont-Regular"]);
    const catalog = standardFontCatalog.filter((f) => f.family === "Arial");
    const own = { family: "Company Font", aliases: ["CompanyFont-Regular"] };
    const restricted = fontPicker(doc, "Arial", { catalog });
    const expanded = fontPicker(doc, "Arial", {
      catalog: extendFontCatalog(catalog, [own], { script: "latin", category: "sans" }),
    });
    doc.body.append(restricted, expanded);
    await loaded(expanded);
    expect([...restricted.options].map((o) => o.value)).toEqual(["Arial"]);
    expect(groups(expanded)).toEqual({ 使っているもの: ["Arial"], 欧文: ["Company Font"] });
  });
});
