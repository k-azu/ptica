// @vitest-environment happy-dom
// The canvas shows a layout or a master in place of a slide and edits it with the same tools and one history.
import {
  addPlaceholder,
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextRun,
  type Deck,
  deleteMasterLayout,
  Editor,
  insertText,
  locateElement,
  type PlaceholderKind,
  type ShapeElement,
  type Slide,
  type SlideElement,
  upsertMasterLayout,
} from "@ptica/core/engine";
import { afterEach, describe, expect, it } from "vitest";
import { SlideCanvas } from "./index.ts";

const canvases: SlideCanvas[] = [];
afterEach(() => {
  for (const canvas of canvases.splice(0)) canvas.dispose();
  document.body.replaceChildren();
});

const background = { kind: "none" } as const;
const box = (id: string, value: string, x = 0) =>
  createShape(id, "rect", createFrame(x, 0, 1000000, 1000000), {
    text: createTextBody(value.split("\n").map((line) => createParagraph(line ? [createTextRun(line)] : []))),
  });
const placeholder = (id: string, kind: PlaceholderKind, sourceId?: string, x = 0): SlideElement => ({
  ...box(id, "", x),
  placeholder: { kind, ...(sourceId && { sourceId }) },
});
const on = (id: string, masterLayoutId: string, elements: SlideElement[]): Slide => ({ ...createSlide(id, elements), masterLayoutId });

/** Slides A and B follow the layout "l1" and C follows "l2", both of the master "m1". The master "m2" has the layout "l3". */
function sample(): Deck {
  const deck = createEmptyDeck();
  const { theme } = deck;
  deck.masters = [
    { id: "m1", name: "M1", background, theme, elements: [box("logo", "Logo", 6000000)] },
    { id: "m2", name: "M2", background, theme, elements: [] },
  ];
  deck.masterLayouts = [
    {
      id: "l1",
      masterId: "m1",
      name: "L1",
      background,
      elements: [placeholder("l1t", "title"), placeholder("l1p", "picture", undefined, 3000000)],
    },
    { id: "l3", masterId: "m2", name: "L3", background, elements: [] },
    { id: "l2", masterId: "m1", name: "L2", background, elements: [placeholder("l2t", "title")] },
  ];
  deck.slides.push(
    on("A", "l1", [placeholder("at", "title", "l1t")]),
    on("B", "l1", [placeholder("bt", "title", "l1t"), box("bx", "abc", 3000000)]),
    on("C", "l2", []),
  );
  return deck;
}

function mount() {
  const editor = new Editor(sample());
  const root = document.createElement("div");
  document.body.append(root);
  const canvas = new SlideCanvas(root, { editor });
  canvases.push(canvas);
  const drawn = () => [...root.querySelectorAll<HTMLElement>(".cx-slide [data-element-id]")].map((el) => el.dataset.elementId);
  const key = (key: string) => {
    const event = new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true });
    root.querySelector(".pg-canvas")!.dispatchEvent(event);
    return event;
  };
  return { editor, canvas, root, drawn, key };
}
const frameOf = (deck: Deck, slide: number) => deck.slides[slide]!.elements[0]!.frame.x;

it("shows a layout or a master in place of the slide, and goes back to the slide and the selection of the list from before", () => {
  const { canvas, drawn } = mount();
  canvas.selectSlide(1);
  canvas.selectSlide(2, { range: true });
  canvas.select(["at"]);
  const before = canvas.state;
  canvas.openDesign("l1");
  expect(canvas.state).toMatchObject({
    slideId: "l1",
    slideIndex: -1,
    design: { backTo: "C" },
    slides: { ids: [], anchor: null },
    selection: [],
  });
  expect(drawn()).toEqual(expect.arrayContaining(["l1t", "l1p"]));
  expect(drawn()).not.toContain("at");
  canvas.openDesign("m1");
  expect(canvas.state).toMatchObject({ slideId: "m1", design: { backTo: "C" } });
  expect(drawn()).toEqual(["logo"]);
  canvas.closeDesign();
  expect(canvas.state).toMatchObject({ slideId: "C", slideIndex: 2, design: null, slides: before.slides, selection: [] });
});

it("edits what is on a layout in the one document, and the slides that follow it change with it", () => {
  const { editor, canvas, root } = mount();
  canvas.openDesign("l1");
  canvas.select(["l1t"]);
  expect(canvas.canExecute("delete")).toBe(true);
  canvas.menu.command("duplicate")!.run!();
  expect(editor.deck.masterLayouts![0]!.elements).toHaveLength(3);
  expect(canvas.state).toMatchObject({ slideId: "l1", selection: [editor.deck.masterLayouts![0]!.elements[2]!.id] });
  canvas.undo();
  expect(canvas.state).toMatchObject({ slideId: "l1", selection: [] });
  canvas.insert({ kind: "shape", geometry: "ellipse" });
  expect(editor.deck.masterLayouts![0]!.elements).toHaveLength(3);
  expect(editor.deck.slides.map(({ elements }) => elements.length)).toEqual([1, 2, 0]);
  canvas.select(["l1t"]);
  root.querySelector(".pg-canvas")!.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowRight", bubbles: true, cancelable: true }));
  const { x } = editor.deck.masterLayouts![0]!.elements[0]!.frame;
  expect(x).toBeGreaterThan(0);
  expect([frameOf(editor.deck, 0), frameOf(editor.deck, 1)]).toEqual([x, x]);
});

it("takes a change back in the order that it was made in, and shows it where it was", () => {
  const { editor, canvas } = mount();
  const move = (elementId: string) =>
    canvas.execute([{ type: "setElementProps", elementId, props: { frame: createFrame(5000000, 0, 1000000, 1000000) } }]);
  move("bx");
  canvas.openDesign("l1");
  move("l1t");
  canvas.openDesign("l2");
  move("l2t");
  canvas.undo();
  expect(canvas.state).toMatchObject({ slideId: "l2", selection: ["l2t"] });
  canvas.undo();
  expect(canvas.state).toMatchObject({ slideId: "l1", selection: ["l1t"], design: { backTo: "A" } });
  canvas.undo();
  expect(canvas.state).toMatchObject({ slideId: "B", selection: ["bx"], design: null });
  expect(editor.canUndo).toBe(false);
  // On a slide, a change of a layout shows as the slide follows it.
  canvas.redo();
  canvas.redo();
  expect(canvas.state).toMatchObject({ slideId: "B", design: null });
  expect(frameOf(editor.deck, 1)).toBe(5000000);
});

it("goes to the next layout or master in the order of the list with the keys for slides, and stays at the ends", () => {
  const { canvas, key } = mount();
  canvas.openDesign("m1");
  const shown = (name: string) => {
    key(name);
    return canvas.state.slideId;
  };
  expect(["PageDown", "PageDown", "PageDown", "PageDown", "PageDown", "PageUp"].map(shown)).toEqual(["l1", "l2", "m2", "l3", "l3", "m2"]);
  canvas.openDesign("m1");
  expect(shown("PageUp")).toBe("m1");
  expect(canvas.state.design).toEqual({ backTo: "A" });
});

it("leaves Escape to the host once nothing is left to leave", () => {
  const { canvas, key } = mount();
  canvas.openDesign("l1");
  canvas.startEditing("l1t");
  key("Escape");
  expect(canvas.state).toMatchObject({ mode: { kind: "select" }, selection: ["l1t"] });
  expect(key("Escape").defaultPrevented).toBe(true);
  expect(canvas.state.selection).toEqual([]);
  expect(key("Escape").defaultPrevented).toBe(false);
  expect(canvas.state.slideId).toBe("l1");
});

describe("a layout that is shown while others change the document", () => {
  const agent = (editor: Editor, operations: Parameters<Editor["transact"]>[0]["operations"]) =>
    expect(editor.transact({ operations, origin: "llm" })).toMatchObject({ ok: true });

  it("keeps showing with its selection when something else changes, and shows what changed on it", () => {
    const { editor, canvas, root } = mount();
    canvas.openDesign("l1");
    canvas.select(["l1t"]);
    agent(editor, [
      { type: "setElementProps", elementId: "bx", props: { name: "Changed" } },
      { type: "insertElement", slideId: "l1", parentId: null, index: 0, element: box("new", "New") },
      { type: "deleteSlide", slideId: "A" },
    ]);
    expect(canvas.state).toMatchObject({ slideId: "l1", selection: ["l1t"], design: { backTo: "B" } });
    expect(root.querySelector('[data-element-id="new"]')).not.toBeNull();
    canvas.closeDesign();
    expect(canvas.state).toMatchObject({ slideId: "B", slideIndex: 0 });
  });

  it("gives its master when it is removed, then the first master that is left, then the slide from before", () => {
    const { editor, canvas } = mount();
    canvas.selectSlide(1);
    canvas.openDesign("l3");
    agent(editor, deleteMasterLayout(editor.deck, "l3"));
    expect(canvas.state).toMatchObject({ slideId: "m2", design: { backTo: "B" } });
    agent(editor, [{ type: "setDeckProps", props: { masters: [editor.deck.masters![0]!] } }]);
    expect(canvas.state).toMatchObject({ slideId: "m1", design: { backTo: "B" } });
    const free = editor.deck.slides.map(({ id }) => ({ type: "setSlideProps", slideId: id, props: { masterLayoutId: null } }) as const);
    const own = ["at", "bt"].map((elementId) => ({ type: "setElementProps", elementId, props: { placeholder: null } }) as const);
    agent(editor, [...own, ...free, { type: "setDeckProps", props: { masterLayouts: null, masters: null } }]);
    expect(canvas.state).toMatchObject({ slideId: "B", slideIndex: 1, design: null, slides: { ids: ["B"] } });
  });

  it("stays through an update of the same document, and goes when another document opens", () => {
    const { editor, canvas } = mount();
    canvas.selectSlide(2);
    canvas.openDesign("l1");
    canvas.select(["l1p"]);
    const next = structuredClone(editor.deck);
    next.masterLayouts![0]!.name = "From the file";
    canvas.setDocument(new Editor(next), {}, { preserveView: true });
    expect(canvas.state).toMatchObject({ slideId: "l1", selection: ["l1p"], design: { backTo: "C" } });
    next.masterLayouts = next.masterLayouts!.filter(({ id }) => id !== "l1");
    for (const slide of next.slides) if (slide.masterLayoutId === "l1") delete slide.masterLayoutId;
    for (const { elements } of next.slides) for (const el of elements) if (el.placeholder) el.placeholder = { kind: el.placeholder.kind };
    canvas.setDocument(new Editor(next), {}, { preserveView: true });
    expect(canvas.state).toMatchObject({ slideId: "m1", selection: [], design: { backTo: "C" } });
    canvas.setDocument(new Editor(sample()), {});
    expect(canvas.state).toMatchObject({ slideId: "A", design: null });
  });
});

it("ends with slides that are added, after the slide from before", () => {
  const { editor, canvas } = mount();
  canvas.selectSlide(1);
  canvas.openDesign("l1");
  expect(canvas.insertSlides({ deck: sample(), images: {} }, ["C"])).toBe(true);
  expect(canvas.state).toMatchObject({ slideIndex: 2, design: null });
  expect(editor.deck.slides).toHaveLength(4);
  // What an undo takes away was a slide, so the slides show.
  canvas.openDesign("l1");
  canvas.undo();
  expect(canvas.state).toMatchObject({ slideId: "C", design: null });
});

it("stays with a change of the layouts and with a drawing on one", () => {
  const { editor, canvas } = mount();
  canvas.openDesign("l1");
  const layout = editor.deck.masterLayouts![0]!;
  canvas.editStructure(() => upsertMasterLayout(editor.deck, { ...layout, name: "Renamed" }), { label: "Rename" });
  expect(canvas.state.slideId).toBe("l1");
  canvas.startDrawing(({ finish }) => finish(box("drawn", ""), "Draw"), "");
  expect(editor.deck.masterLayouts![0]!.elements.at(-1)!.id).toBe("drawn");
  expect(canvas.state).toMatchObject({ slideId: "l1", selection: ["drawn"] });
});

it("shows a layout of a document without slides", () => {
  const { editor, canvas } = mount();
  editor.transact({ operations: editor.deck.slides.map(({ id }) => ({ type: "deleteSlide", slideId: id })) });
  expect(canvas.state).toMatchObject({ slideId: null, design: null });
  canvas.openDesign("l2");
  canvas.insert({ kind: "text" });
  expect(editor.deck.slides).toEqual([]);
  expect(editor.deck.masterLayouts![2]!.elements).toHaveLength(2);
  canvas.closeDesign();
  expect(canvas.state).toMatchObject({ slideId: null, slideIndex: 0, design: null });
});

it("edits the text of any placeholder of a layout, and nothing of what is behind them", () => {
  const { canvas } = mount();
  canvas.openDesign("l1");
  canvas.select(["logo"]);
  canvas.startEditing("logo");
  expect(canvas.state).toMatchObject({ selection: [], mode: { kind: "select" } });
  canvas.startEditing("l1p");
  expect(canvas.state.mode).toMatchObject({ kind: "text", elementId: "l1p" });
});

it("formats one list level of a placeholder of a layout, and adds the levels that it lacks up to that one", () => {
  const { editor, canvas } = mount();
  editor.transact({ operations: addPlaceholder(editor.deck, "l2", "body", "body") });
  const levels = () =>
    (locateElement(editor.deck, "body")!.element as ShapeElement).text!.paragraphs.map(({ level, endStyle }) => [level, endStyle.bold]);
  editor.transact({
    operations: [
      { type: "setElementProps", elementId: "body", props: { text: createTextBody([createParagraph([createTextRun("The goal")])]) } },
    ],
  });
  canvas.openDesign("l2");
  canvas.select(["body"]);
  canvas.text.setDesignLevel("body", 2);
  expect(levels()).toEqual([0, 1, 2].map((level) => [level, false]));
  canvas.text.format({ bold: true });
  expect(levels()).toEqual([0, 1, 2].map((level) => [level, level === 2]));
  expect(canvas.text.currentFormat()?.style.bold).toBe(true);

  // Every paragraph of the level has its format, however many lines the prompt has.
  canvas.text.setDesignLevel("body", 0);
  editor.transact({ operations: insertText(editor.deck, { elementId: "body" }, 8, "\nand why") });
  canvas.text.format({ italic: true });
  const { paragraphs } = (locateElement(editor.deck, "body")!.element as ShapeElement).text!;
  expect(paragraphs.map(({ inlines, endStyle }) => (inlines[0]?.style ?? endStyle).italic)).toEqual([true, true, false, false]);
});
