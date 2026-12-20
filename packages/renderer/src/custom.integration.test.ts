import { type CustomElement, createDeck, createFrame, createSlide } from "@ptica/extension-office/model";
import { CustomRendererRegistry, createSlideView, renderSlide } from "@ptica/renderer";
import { Window } from "happy-dom";
import { expect, it, vi } from "vitest";

it("独自描画はビューごとに生成・更新・破棄し、未知要素は代替枠を表示する", () => {
  const doc = new Window().document as unknown as Document;
  const deck = createDeck();
  const el: CustomElement = {
    type: "custom",
    id: "same",
    name: "独自",
    role: "none",
    description: "",
    frame: createFrame(0, 0, 1000, 1000),
    extension: "test:render",
    dataVersion: 1,
    data: { value: 1 },
    references: { assets: {}, elements: {} },
  };
  deck.slides.push(createSlide("s", [el]));
  let creates = 0,
    updates = 0,
    disposes = 0;
  const registry = new CustomRendererRegistry([
    {
      id: "test:render",
      version: 1,
      create: (element, ctx) => {
        creates++;
        const node = doc.createElement("div");
        node.id = `${ctx.viewId}-${element.id}`;
        node.textContent = JSON.stringify(element.data);
        return {
          element: node,
          update: (e) => {
            updates++;
            node.textContent = JSON.stringify(e.data);
          },
          dispose: () => {
            disposes++;
            node.remove();
          },
        };
      },
    },
  ]);
  const a = createSlideView({ document: doc, customRenderers: registry }),
    b = createSlideView({ document: doc, customRenderers: registry });
  a.update(deck, deck.slides[0]!);
  b.update(deck, deck.slides[0]!);
  expect(creates).toBe(2);
  expect(a.element.querySelector("[id]")!.id).not.toBe(b.element.querySelector("[id]")!.id);
  const next = { ...deck, slides: [{ ...deck.slides[0]!, elements: [{ ...el, data: { value: 2 } }] }] };
  a.update(next, next.slides[0]!);
  expect(updates).toBe(1);
  expect(b.element.textContent).toContain("1");
  a.dispose();
  a.dispose();
  expect(disposes).toBe(1);
  b.update({ ...deck, slides: [createSlide("s")] }, createSlide("s"));
  expect(disposes).toBe(2);
  const missing = createSlideView({ document: doc });
  missing.update(deck, deck.slides[0]!);
  expect(missing.element.querySelector("[data-custom-diagnostic]")).not.toBeNull();
  missing.dispose();
});
it("拡張描画の失敗を要素の診断として返す", () => {
  const doc = new Window().document as unknown as Document,
    deck = createDeck();
  const el: CustomElement = {
    type: "custom",
    id: "bad",
    name: "独自",
    role: "none",
    description: "",
    frame: createFrame(0, 0, 1000, 1000),
    extension: "test:bad",
    dataVersion: 1,
    data: {},
    references: { assets: {}, elements: {} },
  };
  deck.slides.push(createSlide("s", [el]));
  const errors: unknown[] = [];
  const view = createSlideView({
    document: doc,
    customRenderers: new CustomRendererRegistry([
      {
        id: "test:bad",
        version: 1,
        create: () => {
          throw new Error("描画失敗");
        },
      },
    ]),
    onCustomRenderError: (_, e) => errors.push(e),
  });
  view.update(deck, deck.slides[0]!);
  expect(errors).toHaveLength(1);
  expect(view.element.textContent).toContain("test:bad");
  view.dispose();
});

it("独自要素のない別ページ変更も描画Contextへ渡し、破棄の例外で他のビューを残さない", () => {
  const doc = new Window().document as unknown as Document,
    deck = createDeck();
  const el: CustomElement = {
    type: "custom",
    id: "ref",
    name: "独自",
    role: "none",
    description: "",
    frame: createFrame(0, 0, 1000, 1000),
    extension: "test:ref",
    dataVersion: 1,
    data: {},
    references: { assets: {}, elements: {} },
  };
  deck.slides.push(createSlide("s", [el]), createSlide("other"));
  const errors: unknown[] = [];
  const view = createSlideView({
    document: doc,
    onCustomRenderError: (_, e) => errors.push(e),
    customRenderers: new CustomRendererRegistry([
      {
        id: "test:ref",
        version: 1,
        create: () => {
          const node = doc.createElement("div");
          return {
            element: node,
            update: (_, next) => {
              node.textContent = next.deck.slides[1]!.notes;
            },
            dispose: () => {
              throw new Error("解放失敗");
            },
          };
        },
      },
    ]),
  });
  view.update(deck, deck.slides[0]!);
  const next = { ...deck, slides: [deck.slides[0]!, { ...deck.slides[1]!, notes: "別ページの変更" }] };
  view.update(next, next.slides[0]!);
  expect(view.element.textContent).toBe("別ページの変更");
  view.clear();
  expect(errors).toHaveLength(1);
  expect(view.element.children.length).toBe(0);
  view.update(next, next.slides[0]!);
  expect(view.element.children.length).toBe(1);
  view.dispose();
  expect(errors).toHaveLength(2);
});

it("解放エラーの通知先が例外でも残りの独自リソースを解放する", () => {
  const doc = new Window().document as unknown as Document;
  const deck = createDeck();
  const elements: CustomElement[] = ["a", "b"].map((id) => ({
    type: "custom",
    id,
    name: "独自",
    role: "none",
    description: "",
    frame: createFrame(0, 0, 1000, 1000),
    extension: "test:dispose",
    dataVersion: 1,
    data: {},
    references: { assets: {}, elements: {} },
  }));
  deck.slides.push(createSlide("s", elements));
  let disposed = 0;
  const report = vi.spyOn(console, "error").mockImplementation(() => {});
  try {
    const view = createSlideView({
      document: doc,
      onCustomRenderError: () => {
        throw new Error("通知失敗");
      },
      customRenderers: new CustomRendererRegistry([
        {
          id: "test:dispose",
          version: 1,
          create: () => ({
            element: doc.createElement("div"),
            update: () => {},
            dispose: () => {
              disposed++;
              throw new Error("解放失敗");
            },
          }),
        },
      ]),
    });
    view.update(deck, deck.slides[0]!);
    expect(() => view.dispose()).not.toThrow();
    expect(disposed).toBe(2);
    expect(view.element.children.length).toBe(0);
    view.dispose();
    expect(disposed).toBe(2);
  } finally {
    report.mockRestore();
  }
});

it("returns from renderSlide a view whose dispose releases the instances of the custom renderers", () => {
  const doc = new Window().document as unknown as Document;
  const deck = createDeck();
  const element: CustomElement = {
    type: "custom",
    id: "chart",
    name: "",
    role: "none",
    description: "",
    frame: createFrame(0, 0, 1000, 1000),
    extension: "test:owned",
    dataVersion: 1,
    data: {},
    references: { assets: {}, elements: {} },
  };
  deck.slides.push(createSlide("s", [element]));
  const dispose = vi.fn();
  const customRenderers = new CustomRendererRegistry([
    { id: "test:owned", version: 1, create: () => ({ element: doc.createElement("div"), update: () => {}, dispose }) },
  ]);
  const view = renderSlide(deck, deck.slides[0]!, { document: doc, customRenderers });
  expect(view.element.querySelector('[data-element-id="chart"]')).not.toBeNull();
  expect(dispose).not.toHaveBeenCalled();
  view.dispose();
  expect(dispose).toHaveBeenCalledOnce();
});
