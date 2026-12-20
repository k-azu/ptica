// @vitest-environment happy-dom
import {
  applyMasterLayout,
  createEmptyDeck,
  createMasterLayout,
  createSlide,
  Editor,
  masterPlaceholder,
  setPlainText,
  upsertSlideMaster,
} from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { createSlideView } from "./render.ts";

it("マスターのテーマ変更で色とフォントを再描画し、別マスターのDOMは保持する", () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("a"), createSlide("b"));
  const e = new Editor(deck);
  for (const id of ["a", "b"]) {
    const theme = {
      ...deck.theme,
      colors: { ...deck.theme.colors, accent1: id === "a" ? "FF0000" : "0000FF" },
      fonts: { major: { latin: "Arial", eastAsian: "Arial" }, minor: { latin: "Arial", eastAsian: "Arial" } },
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
    e.transact({ operations: setPlainText(e.deck, { elementId: e.deck.slides.find((s) => s.id === id)!.elements[0]!.id }, "ABC") });
  }
  const a = createSlideView(),
    b = createSlideView();
  a.update(e.deck, e.deck.slides[0]!);
  b.update(e.deck, e.deck.slides[1]!);
  expect(a.element.style.background).toBe("rgb(255 0 0)");
  expect(b.element.style.background).toBe("rgb(0 0 255)");
  const node = b.element.firstChild;
  const master = e.deck.masters![0]!;
  e.transact({
    operations: upsertSlideMaster(e.deck, {
      ...master,
      theme: {
        ...master.theme!,
        colors: { ...master.theme!.colors, accent1: "00FF00" },
        fonts: { ...master.theme!.fonts, minor: { latin: "Calibri", eastAsian: "Calibri" } },
      },
    }),
  });
  a.update(e.deck, e.deck.slides[0]!);
  b.update(e.deck, e.deck.slides[1]!);
  expect(a.element.style.background).toBe("rgb(0 255 0)");
  expect(a.element.innerHTML).toContain("Calibri");
  expect(b.element.firstChild).toBe(node);
});
