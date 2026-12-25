// @vitest-environment happy-dom
import { addSlide, createDeck, Editor, masterPlaceholder, upsertMasterLayout } from "@ptica/extension-office/model";
import { afterEach, expect, it } from "vitest";
import { StandardEditor } from "./standard-editor.ts";

let ui: StandardEditor, root: HTMLElement;
afterEach(() => {
  ui.dispose();
  document.body.replaceChildren();
});
/** Slides with these layouts, the first of them a title slide where the layout is "cover". */
function setup(...layouts: string[]) {
  const editor = new Editor(createDeck());
  const master = editor.deck.masters![0]!;
  editor.transact({
    operations: upsertMasterLayout(editor.deck, {
      id: "cover",
      masterId: master.id,
      name: "Cover",
      background: master.background,
      elements: [masterPlaceholder("cover-title", "title"), { ...masterPlaceholder("cover-subtitle", "body"), role: "subtitle" }],
    }),
  });
  for (const [i, layout] of layouts.entries()) editor.transact({ operations: addSlide(editor.deck, `s${i + 1}`, i, layout) });
  root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, { deck: editor.deck });
}
const thumb = (id: string) => root.querySelector<HTMLElement>(`.pg-thumb[data-slide-id="${id}"]`)!;
const item = (name: string) =>
  [...root.querySelectorAll<HTMLButtonElement>("[role=menuitem]")].find((it) => it.firstChild!.textContent === name)!;

const ADD = {
  button: () => root.querySelector<HTMLButtonElement>('.pg-slide-actions button[aria-label="スライドを追加"]')!.click(),
  Enter: () => thumb("s1").dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true, cancelable: true })),
  menu: () => {
    thumb("s1").dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true }));
    item("スライドを追加").click();
  },
};

it.each(Object.entries(ADD))("adds the same slide by the %s", (_name, add) => {
  for (const [layout, next] of [
    ["standard.layout2", "standard.layout2"],
    ["cover", "standard.layout1"],
  ] as const) {
    ui?.dispose();
    document.body.replaceChildren();
    setup(layout, "standard.layout3", "standard.layout3");
    // The slide goes after the one that shows, not after the last selected one.
    ui.canvas.selectSlides(["s1", "s3"], "s1");
    const before = ui.canvas.editor.deck;
    add();
    const { slides } = ui.canvas.editor.deck;
    expect(slides.map(({ id }) => id)).toEqual(["s1", slides[1]!.id, "s2", "s3"]);
    expect(slides[1]!.masterLayoutId).toBe(next);
    expect(ui.canvas.state.slideId).toBe(slides[1]!.id);
    expect([...ui.canvas.state.slides.ids]).toEqual([slides[1]!.id]);
    expect(ui.canvas.state.selection).toEqual([]);
    ui.canvas.undo();
    expect(ui.canvas.editor.deck).toEqual(before);
  }
});

it("shows the new slide when its section is folded", () => {
  setup("standard.layout1", "standard.layout1");
  ui.canvas.execute([
    {
      type: "setDeckProps",
      props: {
        sections: [
          { id: "a", name: "A", slideIds: ["s1"] },
          { id: "b", name: "B", slideIds: ["s2"] },
        ],
      },
    },
  ]);
  ui.canvas.selectSlide(1);
  for (const toggle of root.querySelectorAll<HTMLElement>(".pg-section-title")) toggle.click();
  expect(thumb("s2").hidden).toBe(true);
  ADD.button();
  expect(thumb(ui.canvas.state.slideId!).hidden).toBe(false);
  expect(thumb("s2").hidden).toBe(false);
  expect(thumb("s1").hidden).toBe(true);
});
