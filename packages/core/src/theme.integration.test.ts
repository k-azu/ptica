import { expect, it } from "vitest";
import {
  applyMasterLayout,
  createEmptyDeck,
  createMasterLayout,
  createSlide,
  detachMasterLayout,
  Editor,
  masterPlaceholder,
  pasteElements,
  slideTheme,
  themedDeck,
  upsertSlideMaster,
} from "./index.ts";

function fixture() {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("a"), createSlide("b"));
  const e = new Editor(deck);
  for (const id of ["a", "b"]) {
    const theme = {
      ...deck.theme,
      colors: { ...deck.theme.colors, accent1: id === "a" ? "FF0000" : "0000FF" },
      fonts: { ...deck.theme.fonts, minor: { latin: id === "a" ? "Arial" : "Calibri", eastAsian: "Meiryo" } },
    };
    e.transact({
      operations: upsertSlideMaster(e.deck, {
        id: `m${id}`,
        name: id,
        theme,
        background: { kind: "solid", color: { kind: "theme", value: "accent1" } },
        elements: [masterPlaceholder(`t${id}`, "body")],
      }),
    });
    e.transact({ operations: createMasterLayout(e.deck, `m${id}`, `l${id}`, id) });
    e.transact({ operations: applyMasterLayout(e.deck, id, `l${id}`) });
  }
  return e;
}
it("マスターのテーマをレイアウト経由で参照し、別マスターと既定テーマから独立する", () => {
  const e = fixture(),
    before = e.deck;
  expect(slideTheme(before, before.slides[0]!).colors.accent1).toBe("FF0000");
  expect(slideTheme(before, before.slides[1]!).colors.accent1).toBe("0000FF");
  expect(slideTheme(before, createSlide("none"))).toBe(before.theme);
  for (let i = 0; i < 12; i++) {
    const index = i % 2,
      master = e.deck.masters![index]!;
    expect(e.transact({ operations: upsertSlideMaster(e.deck, { ...master, theme: { ...master.theme!, name: `変更${i}` } }) }).ok).toBe(
      true,
    );
  }
  for (let i = 0; i < 12; i++) expect(e.undo()?.ok).toBe(true);
  expect(e.deck).toEqual(before);
  for (let i = 0; i < 12; i++) expect(e.redo()?.ok).toBe(true);
  expect(slideTheme(e.deck, e.deck.slides[0]!).name).toBe("変更10");
  expect(slideTheme(e.deck, e.deck.slides[1]!).name).toBe("変更11");
});
it("gives the document the theme of a slide, and keeps it as it is for a slide without its own theme", () => {
  const e = fixture(),
    deck = e.deck;
  expect(themedDeck(deck, "a").theme.colors.accent1).toBe("FF0000");
  expect(themedDeck(deck, "b").theme.fonts.minor.latin).toBe("Calibri");
  expect(themedDeck(deck, "b").slides).toBe(deck.slides);
  expect(themedDeck(deck, "missing")).toBe(deck);
  expect(themedDeck(deck, null)).toBe(deck);
});
it("別マスターへの要素貼付と参照解除で元の配色・フォントを維持する", () => {
  const e = fixture(),
    before = e.deck,
    source = before.slides[0]!.elements[0]!;
  expect(e.transact({ operations: pasteElements(e.deck, "b", e.deck, [source.id]).operations }).ok).toBe(true);
  const copied = e.deck.slides[1]!.elements.at(-1)!;
  expect(copied.type === "shape" && copied.text!.paragraphs[0]!.endStyle.fonts.latin).toEqual({ kind: "name", value: "Arial" });
  e.undo();
  expect(e.transact({ operations: detachMasterLayout(e.deck, "a") }).ok).toBe(true);
  expect(e.deck.slides[0]!.background).toEqual({ kind: "solid", color: { kind: "rgb", value: "FF0000" } });
  expect(e.deck.slides[0]!.masterLayoutId).toBeUndefined();
  expect(e.undo()?.ok).toBe(true);
  expect(e.deck).toEqual(before);
});

it("新規のタイトル枠は見出し、本文枠は本文のテーマフォントを参照する", () => {
  for (const [kind, role] of [
    ["title", "major"],
    ["body", "minor"],
  ] as const) {
    const shape = masterPlaceholder(kind, kind);
    expect(shape.text!.paragraphs[0]!.endStyle.fonts).toEqual({
      latin: { kind: "theme", value: role },
      eastAsian: { kind: "theme", value: role },
    });
  }
});
