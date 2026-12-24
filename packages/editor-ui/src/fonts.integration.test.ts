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

describe("端末のフォントの取得", () => {
  it("reports that an unsupported browser cannot list local fonts, and adds no button to the picker", async () => {
    const { win, doc } = environment();
    await expect(queryLocalFontFamilies(win as unknown as Window)).rejects.toThrow("This browser cannot list local fonts");
    const select = fontPicker(doc, "Existing Custom Font");
    doc.body.append(select);
    await vi.waitFor(() => expect(select.getAttribute("aria-busy")).toBe("false"));
    expect(select.value).toBe("Existing Custom Font");
    expect(doc.querySelector("button")).toBeNull();
  });
});

const plainText = (apply: TextFields["apply"]): TextFields => ({
  format: () => ({ style: createTextStyle(), paragraph: createParagraph([]), body: createTextBody([]) }),
  mixed: new Set(),
  theme: createEmptyDeck().theme,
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

it.each(["Yu Gothic", "YuGothic", "游ゴシック体"])("%s を検出して共通の游ゴシック候補を使い、現在値を保持する", async (family) => {
  const { doc } = environment([family]);
  const catalog = await getFontChoices(doc);
  expect(catalog.filter((f) => ["游ゴシック", "YuGothic", "Yu Gothic", "游ゴシック体"].includes(f.family))).toEqual([
    { family: "游ゴシック", supported: true, group: "Windows / macOS", status: "available" },
  ]);
  // UI用の書体は別のフォントなので、游ゴシックが見つかっても利用可能にしない。
  expect(catalog.find((f) => f.family === "Yu Gothic UI")?.status).toBe("unavailable");
  const select = fontPicker(doc, family);
  doc.body.append(select);
  await vi.waitFor(() => expect(select.getAttribute("aria-busy")).toBe("false"));
  expect(select.value).toBe(family);
  expect(select.selectedOptions[0]!.disabled).toBe(false);
});

it("aligns the text while the field of its size holds a wrong value", () => {
  const { doc } = environment();
  const apply = vi.fn();
  characterFields(doc.body, plainText(apply));
  paragraphFields(doc.body, plainText(apply), {});
  const size = doc.querySelector<HTMLInputElement>('[aria-label="文字の大きさ(pt)"]')!;
  size.value = "0";
  size.dispatchEvent(new doc.defaultView!.Event("change", { bubbles: true }));
  expect(apply).not.toHaveBeenCalled();
  doc.querySelector<HTMLButtonElement>('[aria-label="横揃え"] [role="radio"][aria-label="中央揃え"]')!.click();
  expect(apply).toHaveBeenLastCalledWith({}, { align: "center" }, undefined);
  expect(doc.querySelector('[role="radio"][aria-label="中央揃え"]')!.getAttribute("aria-checked")).toBe("true");
});

describe("対応フォントの一覧による選択欄", () => {
  it("一覧に無い現在値は名前を保ったまま「未対応」と表示し、一覧外の欄に置く", async () => {
    const { doc } = environment();
    const select = fontPicker(doc, "Existing Custom Font");
    doc.body.append(select);
    await vi.waitFor(() => expect(select.getAttribute("aria-busy")).toBe("false"));
    expect(select.value).toBe("Existing Custom Font");
    const option = select.selectedOptions[0]!;
    expect(option.textContent).toBe("Existing Custom Font（未対応）");
    expect(option.disabled).toBe(false);
    expect(option.parentElement?.getAttribute("label")).toBe("対応一覧にないフォント");
    // 一覧のフォントは、一覧外の欄に混ざらない。
    expect(select.querySelector('optgroup[label="対応一覧にないフォント"] option[value="Arial"]')).toBeNull();
  });

  it("ホストが渡した一覧だけを候補にし、外したフォントを使った文書では未対応と表示する", async () => {
    const { doc } = environment();
    const select = fontPicker(doc, "Arial", {
      catalog: standardFontCatalog.filter((font) => ["メイリオ", "Noto Sans JP"].includes(font.family)),
    });
    doc.body.append(select);
    await vi.waitFor(() => expect(select.getAttribute("aria-busy")).toBe("false"));
    expect([...select.options].map((o) => o.textContent)).toEqual(["メイリオ", "Noto Sans JP", "Arial（未対応）"]);
    expect(select.value).toBe("Arial");
  });
});

describe("エディタごとの候補", () => {
  it("同じDocumentでも別の一覧を持つ欄を作り直せる", async () => {
    const { doc } = environment(["Arial", "Courier New"]);
    const a = { catalog: standardFontCatalog.filter((f) => f.family === "Arial") };
    const b = { catalog: standardFontCatalog.filter((f) => f.family === "Courier New") };
    const first = fontPicker(doc, "Arial", a);
    const second = fontPicker(doc, "Courier New", b);
    const recreated = fontPicker(doc, "Arial", a);
    doc.body.append(first, second, recreated);
    await vi.waitFor(() => expect(recreated.getAttribute("aria-busy")).toBe("false"));
    expect([...first.options].map((o) => o.value)).toEqual(["Arial"]);
    expect([...second.options].map((o) => o.value)).toEqual(["Courier New"]);
    expect([...recreated.options].map((o) => o.textContent)).toEqual(["Arial"]);
  });

  it("端末のフォントを足した一覧は、渡した欄にだけ出る", async () => {
    const { doc } = environment(["Arial", "CompanyFont-Regular"]);
    const catalog = standardFontCatalog.filter((f) => f.family === "Arial");
    const restricted = fontPicker(doc, "Arial", { catalog });
    const expanded = fontPicker(doc, "Arial", {
      catalog: extendFontCatalog(catalog, [{ family: "Company Font", aliases: ["CompanyFont-Regular"] }], {
        script: "latin",
        category: "sans",
      }),
    });
    const current = fontPicker(doc, "Existing Font", { catalog });
    doc.body.append(restricted, expanded, current);
    await vi.waitFor(() => expect(current.getAttribute("aria-busy")).toBe("false"));
    expect([...restricted.options].map((o) => o.value)).toEqual(["Arial"]);
    expect(expanded.querySelector<HTMLOptionElement>('option[value="Company Font"]')?.disabled).toBe(false);
    expect([...current.options].map((o) => o.value)).toEqual(["Arial", "Existing Font"]);
    expect(current.value).toBe("Existing Font");
  });

  it.each(["Yu Gothic", "YuGothic", "游ゴシック体"])("別名 %s の現在値を未対応にしない", async (family) => {
    const { doc } = environment([family]);
    const select = fontPicker(doc, family);
    doc.body.append(select);
    await vi.waitFor(() => expect(select.getAttribute("aria-busy")).toBe("false"));
    expect(select.value).toBe(family);
    expect(select.selectedOptions[0]!.textContent).toBe(family);
    expect(select.selectedOptions[0]!.parentElement?.getAttribute("label")).toBe("利用可能");
  });
});
