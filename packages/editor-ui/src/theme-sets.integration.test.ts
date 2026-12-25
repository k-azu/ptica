// @vitest-environment happy-dom
// The sets of colors and fonts of the theme, in the settings of the document and in the editor of the masters.

import { createDeck, createSlide, type Theme } from "@ptica/extension-office/model";
import { afterEach, describe, expect, it } from "vitest";
import { exportPptx, importPptx } from "../../../tests/fixtures/office-sdk.ts";
import { nextFrame, setField } from "../../../tests/fixtures/panel.ts";
import { StandardEditor } from "./standard-editor.ts";
import { COLOR_SETS, colorSetName, FONT_SETS, fontSetName } from "./theme-sets.ts";

let ui: StandardEditor;
afterEach(() => {
  ui?.dispose();
  document.body.replaceChildren();
});

const own = "この文書";
const press = (host: ParentNode, name: string) =>
  [...host.querySelectorAll("button")].find((button) => (button.getAttribute("aria-label") ?? button.textContent) === name)!.click();
/** The settings of the document that show in host. */
function fields(host: ParentNode) {
  const field = <T extends HTMLElement>(label: string) => host.querySelector<T>(`.pg-inspector [aria-label="${label}"]`)!;
  const set = (label: string) => field<HTMLSelectElement>(label);
  return {
    field,
    set,
    names: (label: string) => [...set(label).options].map(({ textContent }) => textContent),
    chosen: (label: string) => set(label).selectedOptions[0]!.textContent,
    choose: async (label: string, name: string) => {
      await setField(set(label), [...set(label).options].find(({ textContent }) => textContent === name)!.value);
      await nextFrame();
    },
  };
}
/** The slide has the theme of the document, or with ofMaster that of the master. */
async function setup(change?: (theme: Theme) => void, ofMaster = false) {
  const deck = createDeck();
  deck.slides.push({ ...createSlide("s"), ...(ofMaster && { masterLayoutId: deck.masterLayouts![0]!.id }) });
  change?.(deck.theme);
  ui = new StandardEditor(document.body, { deck });
  ui.canvas.select([]);
  document.querySelector<HTMLButtonElement>('.pg-scope-bar button[data-scope="document"]')!.click();
  await nextFrame();
  return { ...fields(document), theme: () => ui.canvas.editor.deck.theme };
}

const luminance = (rgb: string) => {
  const [r, g, b] = [0, 2, 4].map((at) => {
    const part = Number.parseInt(rgb.slice(at, at + 2), 16) / 255;
    return part <= 0.04045 ? part / 12.92 : ((part + 0.055) / 1.055) ** 2.4;
  }) as [number, number, number];
  return 0.2126 * r + 0.7152 * g + 0.0722 * b;
};
const contrast = (a: string, b: string) => {
  const [low, high] = [luminance(a), luminance(b)].sort((x, y) => x - y) as [number, number];
  return (high + 0.05) / (low + 0.05);
};
// The first set is the theme that new documents always had.
it.each([...COLOR_SETS].slice(1))("keeps texts and links readable on both light colors in the set %s", (_name, colors) => {
  for (const ground of [colors.lt1, colors.lt2]) {
    for (const text of [colors.dk1, colors.dk2]) expect(contrast(text, ground)).toBeGreaterThan(7);
    for (const link of [colors.hlink, colors.folHlink]) expect(contrast(link, ground)).toBeGreaterThan(4.5);
  }
});

describe("in the settings of the document", () => {
  it("names the sets of a new document, and changes all colors at once in one undo step", async () => {
    const { names, chosen, choose, field, theme } = await setup();
    const before = theme();
    expect(names("配色の組")).toEqual(["標準", "青", "緑", "赤", "灰色", "見分けやすい色"]);
    expect(chosen("配色の組")).toBe("標準");
    await choose("配色の組", "青");
    expect(theme()).toEqual({ ...before, colors: COLOR_SETS.get("青") });
    expect(chosen("配色の組")).toBe("青");
    expect(field<HTMLInputElement>("アクセント 1").value.toUpperCase()).toBe("#1F4E9E");
    expect(ui.canvas.editor.undo()?.ok).toBe(true);
    expect(theme()).toEqual(before);
    await nextFrame();
    expect(chosen("配色の組")).toBe("標準");
  });

  it("changes the fonts of both scripts with a set, and one font alone after it", async () => {
    const { names, chosen, choose, field, theme } = await setup();
    const { colors } = theme();
    expect(names("フォントの組")).toEqual([
      "游ゴシック／游ゴシック",
      "游明朝／游ゴシック",
      "メイリオ／メイリオ",
      "BIZ UDPゴシック／同じ",
      "Noto Sans JP／同じ",
    ]);
    expect(chosen("フォントの組")).toBe("游ゴシック／游ゴシック");
    await choose("フォントの組", "游明朝／游ゴシック");
    expect(theme().fonts).toEqual({
      major: { latin: "游明朝", eastAsian: "游明朝" },
      minor: { latin: "游ゴシック", eastAsian: "游ゴシック" },
    });
    expect(theme().colors).toEqual(colors);
    await setField(field<HTMLSelectElement>("見出し 日本語フォント"), "游ゴシック");
    await nextFrame();
    expect(theme().fonts.major).toEqual({ latin: "游ゴシック", eastAsian: "游ゴシック" });
    expect(names("フォントの組")[0]).toBe(own);
    expect(chosen("フォントの組")).toBe(own);
  });

  it("offers a theme in no set as この文書 on top, until another is chosen", async () => {
    const { names, chosen, choose, theme } = await setup(({ colors, fonts }) => {
      colors.accent2 = "123456";
      fonts.minor.latin = "Arial";
    });
    for (const label of ["配色の組", "フォントの組"]) {
      expect(names(label)[0]).toBe(own);
      expect(chosen(label)).toBe(own);
    }
    await choose("配色の組", "標準");
    expect(theme().colors.accent2).toBe("E97132");
    expect(names("配色の組")).not.toContain(own);
    expect(chosen("フォントの組")).toBe(own);
  });

  it("leaves the set when one color changes", async () => {
    const { chosen, choose, field, theme } = await setup();
    await choose("配色の組", "緑");
    await setField(field<HTMLInputElement>("アクセント 1"), "#ff0000");
    await nextFrame();
    expect(theme().colors).toEqual({ ...COLOR_SETS.get("緑"), accent1: "FF0000" });
    expect(chosen("配色の組")).toBe(own);
  });
});

it("changes the theme of a master in the editor of the masters, and keeps that of the document", async () => {
  const { theme } = await setup(undefined, true);
  const before = theme();
  press(document, "マスターを編集");
  const dialog = document.querySelector<HTMLDialogElement>('dialog[aria-label="マスター編集"]')!;
  dialog.querySelector<HTMLButtonElement>('.pg-scope-bar button[data-scope="document"]')!.click();
  await nextFrame();
  await fields(dialog).choose("配色の組", "赤");
  await fields(dialog).choose("フォントの組", "メイリオ／メイリオ");
  press(dialog, "変更を保存して終了");
  await nextFrame();
  const { masters } = ui.canvas.editor.deck;
  expect(theme()).toEqual(before);
  expect(masters![0]!.theme).toEqual({ ...before, colors: COLOR_SETS.get("赤"), fonts: FONT_SETS.get("メイリオ／メイリオ") });
  expect(fields(document).chosen("配色の組")).toBe("赤");
});

it("finds the sets again in an exported presentation", async () => {
  const fonts = [...FONT_SETS.keys()];
  for (const [index, name] of [...COLOR_SETS.keys()].entries()) {
    const fontName = fonts[index % fonts.length]!;
    const deck = createDeck();
    deck.theme = { ...deck.theme, colors: { ...COLOR_SETS.get(name)! }, fonts: { ...FONT_SETS.get(fontName)! } };
    const { theme } = importPptx((await exportPptx(deck)).data).deck;
    expect([colorSetName(theme.colors), fontSetName(theme.fonts)]).toEqual([name, fontName]);
  }
});
