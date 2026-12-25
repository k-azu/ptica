import {
  addSlide,
  createDeck,
  createFrame,
  createImage,
  createLine,
  createShape,
  createTable,
  type Deck,
  Editor,
  setPlainText,
  slideTheme,
} from "@ptica/core/app-api";
import {
  createParagraph,
  createTextBody,
  createTextBox,
  createTextRun,
  importSlides,
  type SlideFit,
  type SlideLook,
} from "@ptica/core/engine";
import { expect, it } from "vitest";

const PNG = { kind: "image", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 } as const;
const BYTES: Record<string, string> = { logo: "logo", photo: "photo" };

/** Another document: its master has a logo and a table, and its slide "s1" a photo and a text that the person moved. */
function foreign(size?: Deck["slideSize"]): Deck {
  const deck = createDeck();
  if (size) deck.slideSize = size;
  const master = deck.masters![0]!;
  master.name = "よその原本";
  master.theme = structuredClone(deck.theme);
  master.theme.colors.accent1 = "112233";
  master.background = { kind: "solid", color: { kind: "theme", value: "accent1" } };
  for (const layout of deck.masterLayouts!) layout.background = master.background;
  deck.assets = ["logo", "photo"].map((id) => ({ ...PNG, id, uri: `asset:${id}` }));
  master.elements.push(
    createImage("master-logo", "logo", createFrame(0, 0, 1000000, 1000000)),
    createTable("master-table", createFrame(0, 1000000, 1000000, 1000000), 2, 2),
  );
  const editor = new Editor(deck);
  const run = (operations: Parameters<typeof editor.transact>[0]["operations"]) => expect(editor.transact({ operations }).ok).toBe(true);
  run(addSlide(editor.deck, "s1", 0, "standard.layout1"));
  run(addSlide(editor.deck, "s2", 1, "standard.layout2"));
  const [title, body] = editor.deck.slides[0]!.elements;
  run(setPlainText(editor.deck, { elementId: title!.id }, "題"));
  run(setPlainText(editor.deck, { elementId: body!.id }, "本文"));
  run([
    { type: "setElementProps", elementId: body!.id, props: { frame: { ...body!.frame, x: body!.frame.x + 500000 } } },
    { type: "insertElement", slideId: "s1", parentId: null, index: 9, element: createImage("s1-photo", "photo", createFrame(0, 0, 9, 9)) },
    {
      type: "insertElement",
      slideId: "s1",
      parentId: null,
      index: 9,
      element: createShape("s1-box", "rect", createFrame(2000000, 0, 9, 9)),
    },
    {
      type: "insertElement",
      slideId: "s1",
      parentId: null,
      index: 9,
      element: createLine("s1-line", { x: 9, y: 0 }, { x: 2000000, y: 0 }, { connections: { end: { elementId: "s1-box", side: "left" } } }),
    },
  ]);
  return editor.deck;
}
/** The document that the slides go to, with one slide on its own master. */
function target(): Editor {
  const editor = new Editor(createDeck());
  editor.transact({ operations: addSlide(editor.deck, "here", 0, "standard.layout1") });
  return editor;
}
/** Imports slides as a paste does, and returns what came. The images of the document are those that came with their bytes. */
function run(
  editor: Editor,
  source: Deck,
  ids: string[],
  {
    look = "source",
    fit = "contain",
    index = 1,
    prefix = "new-",
  }: { look?: SlideLook; fit?: SlideFit; index?: number; prefix?: string } = {},
  bytes: Record<string, string> = {},
) {
  const sameImage = (sourceId: string, id: string) => bytes[id] === BYTES[sourceId];
  const result = importSlides(editor.deck, source, ids, { index, prefix, look, fit, sameImage });
  expect(editor.transact({ operations: result.operations })).toMatchObject({ ok: true });
  for (const [id, original] of Object.entries(result.assetIds)) bytes[id] = BYTES[original]!;
  return { ...result, bytes, slides: result.slideIds.map((id) => editor.deck.slides.find((slide) => slide.id === id)!) };
}

it("brings slides with their master, their layouts and their images", () => {
  const editor = target();
  const source = foreign();
  const before = editor.deck;
  const { slides, assetIds, ownDesign } = run(editor, source, ["s1", "s2"]);
  const { deck } = editor;
  expect(deck.slides.map(({ id }) => id)).toEqual(["here", "new-s0", "new-s1"]);
  expect(ownDesign).toBe(true);
  expect(deck.masters!.map(({ name }) => name)).toEqual([before.masters![0]!.name, "よその原本"]);
  // Only the layouts that the slides use come along.
  expect(deck.masterLayouts!.slice(before.masterLayouts!.length).map(({ name }) => name)).toEqual(
    source.masterLayouts!.slice(0, 2).map(({ name }) => name),
  );
  expect(slideTheme(deck, slides[0]!).colors.accent1).toBe("112233");
  expect(Object.values(assetIds).toSorted()).toEqual(["logo", "photo"]);
  expect(slides[0]!.elements.map(({ frame }) => frame)).toEqual(source.slides[0]!.elements.map(({ frame }) => frame));
  const layout = deck.masterLayouts!.find(({ id }) => id === slides[0]!.masterLayoutId)!;
  for (const element of slides[0]!.elements.slice(0, 2))
    expect(layout.elements.map(({ id }) => id)).toContain(element.placeholder!.sourceId);
  const line = slides[0]!.elements[4]!;
  expect(line.type === "shape" && line.connections?.end?.elementId).toBe(slides[0]!.elements[3]!.id);
  editor.undo();
  expect(editor.deck).toEqual(before);
});

it("adds a master, a layout and an image only when the document does not have the same", () => {
  const editor = target();
  const source = foreign();
  const { bytes } = run(editor, source, ["s1"]);
  const { masters, masterLayouts, assets } = editor.deck;
  const again = run(editor, source, ["s1", "s2"], { index: 2, prefix: "again-" }, bytes);
  expect(editor.deck.masters).toEqual(masters);
  expect(editor.deck.masterLayouts).toHaveLength(masterLayouts!.length + 1);
  expect(editor.deck.assets).toEqual(assets);
  // Beside slides of the same master, they look as those do.
  expect(again.ownDesign).toBe(false);
  const layout = editor.deck.masterLayouts!.find(({ id }) => id === again.slides[1]!.masterLayoutId)!;
  expect(layout.masterId).toBe(masters![1]!.id);
  expect(layout.elements.map(({ id }) => id)).toContain(again.slides[1]!.elements[0]!.placeholder!.sourceId);
  // Another picture in the master makes it another master.
  run(editor, source, ["s1"], { index: 2, prefix: "other-" }, {});
  expect(editor.deck.masters).toHaveLength(3);
});

it("gives slides the layouts, the colors and the fonts of the document, and keeps what the person changed", () => {
  const editor = target();
  const source = foreign();
  const here = createDeck();
  const { slides, assetIds, ownDesign } = run(editor, source, ["s1", "s2"], { look: "document" });
  const { deck } = editor;
  expect([deck.masters, deck.masterLayouts]).toEqual([here.masters, here.masterLayouts]);
  expect(ownDesign).toBe(false);
  expect(slides.map(({ masterLayoutId }) => masterLayoutId)).toEqual(["standard.layout1", "standard.layout2"]);
  expect(slides[0]!.background).toEqual(here.masterLayouts![0]!.background);
  expect(Object.values(assetIds)).toEqual(["photo"]);
  const [title, body] = slides[0]!.elements;
  const [layoutTitle, layoutBody] = here.masterLayouts![0]!.elements.filter((element) => element.placeholder);
  expect(title!.frame).toEqual(layoutTitle!.frame);
  expect(body!.frame.x).toBe(layoutBody!.frame.x + 500000);
  expect([title!.placeholder!.sourceId, body!.placeholder!.sourceId]).toEqual([layoutTitle!.id, layoutBody!.id]);
});

it("takes the layout of the same name, then one with the same places, and leaves no empty place without one", () => {
  const source = structuredClone(foreign());
  source.masterLayouts![1]!.name = "別の名前";
  const editor = target();
  expect(run(editor, source, ["s2"], { look: "document" }).slides[0]!.masterLayoutId).toBe("standard.layout2");
  const one = editor.deck.masterLayouts!.slice(0, 1).map((layout) => ({
    ...layout,
    elements: layout.elements.filter((element) => element.placeholder?.kind !== "body"),
  }));
  const plain = new Editor({ ...createDeck(), masterLayouts: one, defaultMasterLayoutId: one[0]!.id });
  const { slides } = run(plain, source, ["s1", "s2"], { look: "document", index: 0 });
  const kinds = (index: number) => slides[index]!.elements.map(({ placeholder }) => placeholder?.kind);
  // The text of the first slide stays without a place in the layout. The second slide has only empty ones.
  expect(kinds(0).slice(0, 2)).toEqual(["title", undefined]);
  expect(kinds(1)).toEqual(["title"]);
});

it.each([
  ["contain", 0.75, 1524000, 0],
  ["cover", 1, 0, -1143000],
] as const)("fits slides of another size: %s", (fit, factor, dx, dy) => {
  const wide = target();
  const { cx, cy } = wide.deck.slideSize;
  const source = foreign({ cx, cy: (cx * 3) / 4 });
  expect(cy).toBe((cx * 9) / 16);
  const { slides } = run(wide, source, ["s1"], { fit });
  const [from, to] = [source.slides[0]!.elements[0]!, slides[0]!.elements[0]!];
  if (from.type !== "shape" || to.type !== "shape") throw new Error("not a shape");
  expect(to.frame).toMatchObject({
    x: Math.round(from.frame.x * factor) + dx,
    y: Math.round(from.frame.y * factor) + dy,
    cx: Math.round(from.frame.cx * factor),
  });
  const size = (element: typeof to) => element.text!.paragraphs[0]!.inlines[0]!.style.size;
  expect(size(to)).toBe(Math.round(size(from) * factor));
  const logo = wide.deck.masters![1]!.elements.find(({ type }) => type === "image")!;
  expect(logo.frame).toMatchObject({ x: dx, y: dy, cx: 1000000 * factor });
  // The same slides again find the master that was made to fit.
  const { masters } = wide.deck;
  run(
    wide,
    source,
    ["s1"],
    { fit, prefix: "again-" },
    { ...BYTES, ...Object.fromEntries(wide.deck.assets.map(({ id }) => [id, source.assets[Number(id.at(-1))]!.id])) },
  );
  expect(wide.deck.masters).toEqual(masters);
});

it("puts slides of another size on the places of a layout of the document", () => {
  const editor = target();
  const { cx } = editor.deck.slideSize;
  const { slides } = run(editor, foreign({ cx, cy: (cx * 3) / 4 }), ["s1"], { look: "document" });
  expect(slides[0]!.elements[0]!.frame).toEqual(editor.deck.slides[0]!.elements[0]!.frame);
});

it("resolves the colors of a slide without a layout, or leaves them to the document", () => {
  const source = createDeck();
  source.theme.colors.accent1 = "112233";
  source.slides = [
    {
      id: "s",
      notes: "",
      background: { kind: "none" },
      elements: [
        createShape("box", "rect", createFrame(0, 0, 9, 9), { fill: { kind: "solid", color: { kind: "theme", value: "accent1" } } }),
      ],
    },
  ];
  const fill = (look: SlideLook) => {
    const { slides, ownDesign } = run(target(), source, ["s"], { look });
    const [box] = slides[0]!.elements;
    return [box?.type === "shape" && box.fill.kind === "solid" && box.fill.color.kind, ownDesign];
  };
  expect([fill("source"), fill("document")]).toEqual([
    ["rgb", true],
    ["theme", false],
  ]);
});

it("lets slides of the document follow their layout as it is now, without a second one", () => {
  const editor = new Editor(foreign());
  const source = editor.deck;
  const title = source.masterLayouts![0]!.elements.find((element) => element.placeholder?.kind === "title")!;
  const frame = { ...title.frame, y: title.frame.y + 700000 };
  const masterLayouts = source.masterLayouts!.map((layout) => ({
    ...layout,
    elements: layout.elements.map((element) => (element === title ? { ...element, frame } : element)),
  }));
  editor.transact({ operations: [{ type: "setDeckProps", props: { masterLayouts } }] });
  const { operations } = importSlides(editor.deck, source, ["s1", "s2"], {
    ...{ index: 2, prefix: "n-", look: "source", fit: "contain", sameDocument: true },
    sameImage: (a, b) => a === b,
  });
  expect(operations.map(({ type }) => type)).toEqual(["insertSlide", "insertSlide"]);
  expect(editor.transact({ operations })).toMatchObject({ ok: true });
  const frames = (index: number) => editor.deck.slides[index]!.elements.slice(0, 2).map((element) => element.frame);
  // The text stays where the person moved it.
  expect(frames(2)).toEqual([frame, source.slides[0]!.elements[1]!.frame]);
});

it("fills the place that a text had among those of its kind, also when the one before it is gone", () => {
  const editor = new Editor(createDeck());
  const two = editor.deck.masterLayouts!.find(
    (layout) => layout.elements.filter((element) => element.placeholder?.kind === "body" && element.role === "body").length === 2,
  )!;
  editor.transact({ operations: addSlide(editor.deck, "s", 0, two.id) });
  const [, left, right] = editor.deck.slides[0]!.elements;
  editor.transact({ operations: [{ type: "deleteElement", elementId: left!.id }] });
  const { slides } = run(target(), editor.deck, ["s"], { look: "document" });
  expect(slides[0]!.elements.map(({ placeholder }) => placeholder!.sourceId)).toContain(right!.placeholder!.sourceId);
  expect(slides[0]!.elements).toHaveLength(2);
});

it("keeps the links between slides that come together, and those to slides of the same document", () => {
  const source = foreign();
  const editor = new Editor(source);
  const [title, body] = source.slides[0]!.elements;
  for (const [element, slideId] of [
    [title, "s2"],
    [body, "s1"],
  ] as const)
    editor.transact({ operations: [{ type: "formatText", elementId: element!.id, from: 0, to: 1, style: { link: { slideId } } }] });
  const links = (deck: Deck, sameDocument: boolean, ids: string[]) => {
    const { operations } = importSlides(deck, editor.deck, ids, {
      ...{ index: 0, prefix: "n-", look: "source", fit: "contain", sameDocument },
      sameImage: () => true,
    });
    const insert = operations.find((operation) => operation.type === "insertSlide")!;
    return insert.type === "insertSlide"
      ? insert.slide.elements.slice(0, 2).map((element) => {
          const inline = element.type === "shape" ? element.text!.paragraphs[0]!.inlines[0]! : undefined;
          return inline?.type === "text" && inline.style.link && "slideId" in inline.style.link ? inline.style.link.slideId : undefined;
        })
      : [];
  };
  expect(links(target().deck, false, ["s1", "s2"])).toEqual(["n-s1", "n-s0"]);
  expect(links(target().deck, false, ["s1"])).toEqual([undefined, "n-s0"]);
  expect(links(editor.deck, true, ["s1"])).toEqual(["s2", "n-s0"]);
});

it("redirects links on imported masters and layouts and removes links outside the copied slides", () => {
  const source = structuredClone(foreign());
  const box = (id: string, slideId: string) =>
    createTextBox(id, createFrame(0, 0, 3000000, 1000000), createTextBody([createParagraph([createTextRun("Go", { link: { slideId } })])]));
  source.masters![0]!.elements.push(box("master-link", "s1"));
  source.masterLayouts!.find((layout) => layout.id === "standard.layout1")!.elements.push(box("layout-link", "here"));
  const editor = target();
  const { slideIds } = run(editor, source, ["s1"]);
  const links = [editor.deck.masters!.at(-1)!, editor.deck.masterLayouts!.at(-1)!].map((surface) => {
    const element = surface.elements.at(-1)!;
    if (element.type !== "shape") throw new Error("Missing link box");
    const run = element.text!.paragraphs[0]!.inlines[0]!;
    expect(run).toMatchObject({ text: "Go" });
    return run.style.link;
  });
  expect(links).toEqual([{ slideId: slideIds[0] }, undefined]);
});

it("shares the master of the same document when it links to the copied slide and the layout is gone", () => {
  const source = structuredClone(foreign());
  const text = createTextBody([createParagraph([createTextRun("Go", { link: { slideId: "s1" } })])]);
  source.masters![0]!.elements.push(createTextBox("master-link", createFrame(0, 0, 3000000, 1000000), text));
  const deck = structuredClone(source);
  deck.slides = deck.slides.filter(({ id }) => id !== "s1");
  deck.masterLayouts = deck.masterLayouts!.filter(({ id }) => id !== "standard.layout1");
  deck.defaultMasterLayoutId = "standard.layout2";
  const editor = new Editor(deck);
  const { operations } = importSlides(editor.deck, source, ["s1"], {
    ...{ index: 0, prefix: "n-", look: "source", fit: "contain", sameDocument: true },
    sameImage: (from, to) => from === to,
  });
  expect(editor.transact({ operations }).ok).toBe(true);
  expect(editor.deck.masters).toEqual(source.masters);
  expect(editor.deck.masterLayouts!.length).toBe(source.masterLayouts!.length);
});

it("refuses slides that the source does not have", () => {
  const options = { index: 0, prefix: "n-", look: "source", fit: "contain", sameImage: () => false } as const;
  for (const ids of [[], ["missing"], ["s1", "s1"]])
    expect(() => importSlides(target().deck, foreign(), ids, options)).toThrow("each once");
});
