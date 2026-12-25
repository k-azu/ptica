// @vitest-environment happy-dom
import {
  applyMasterLayout,
  createEmptyDeck,
  createFrame,
  createMasterLayout,
  createShape,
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

it("draws a layout and a master by themselves, with the graphics behind them that take no pointer", () => {
  const e = new Editor(createEmptyDeck());
  const graphic = (id: string) => createShape(id, "rect", createFrame(0, 0, 1000, 1000));
  const theme = { ...e.deck.theme, colors: { ...e.deck.theme.colors, accent1: "00FF00" } };
  const background = { kind: "solid", color: { kind: "theme", value: "accent1" } } as const;
  const number = masterPlaceholder("number", "slideNumber");
  const elements = [masterPlaceholder("title", "title"), number, graphic("logo")];
  e.transact({ operations: upsertSlideMaster(e.deck, { id: "m", name: "M", theme, background, elements }) });
  e.transact({ operations: createMasterLayout(e.deck, "m", "l", "L") });
  const view = createSlideView({ showPlaceholders: true });
  const drawn = () =>
    [...view.element.querySelectorAll<HTMLElement>(":scope > [data-element-id]")].map((node) => [
      node.dataset.elementId,
      node.style.pointerEvents,
    ]);
  const layout = e.deck.masterLayouts![0]!;
  view.update(e.deck, layout);
  // The document shows no page numbers, but the place of one is there to be moved.
  expect(drawn()).toEqual([["logo", "none"], ...layout.elements.map(({ id }) => [id, ""])]);
  expect(view.element.dataset.slideId).toBe("l");
  expect(view.element.style.background).toBe("rgb(0 255 0)");
  expect(view.element.textContent).toContain("‹#›");
  expect(view.element.textContent).toContain("タイトルを入力");
  // The same graphic is one of the master's own elements there.
  view.update(e.deck, e.deck.masters![0]!);
  expect(drawn()).toEqual(elements.map(({ id }) => [id, ""]));
  view.update(e.deck, layout);
  expect(drawn()[0]).toEqual(["logo", "none"]);
});
