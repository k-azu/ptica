import {
  createDeck,
  createFrame,
  createGroup,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  type Deck,
  Editor,
  type Operation,
} from "@ptica/core/app-api";
import { describe, expect, it } from "vitest";
import {
  type CanvasDecks,
  type CanvasModel,
  elementBeside,
  enterMode,
  exitMode,
  initialModel,
  normalize,
  openDocument,
  openGroup,
  selectCells,
  selectElements,
  selectSlide,
  setBrush,
  slideElements,
  stepOut,
} from "./canvas-state.ts";

const text = (value: string) => createTextBody([createParagraph([createTextRun(value)])]);

/** Slide A holds a shape "img", a text box "t", a table "table" and a group "g" of "g1" and "g2"; slide B holds "b1". */
function sampleEditor(): Editor {
  const deck = createDeck();
  deck.slides.push(
    createSlide("A", [
      createShape("img", "rect", createFrame(0, 0, 1000000, 1000000)),
      createTextBox("t", createFrame(2000000, 0, 3000000, 1000000), text("abc")),
      createTable("table", createFrame(0, 2000000, 3000000, 1000000), 2, 2),
      createGroup("g", [
        createShape("g1", "rect", createFrame(4000000, 2000000, 500000, 500000)),
        createTextBox("g2", createFrame(5000000, 2000000, 500000, 500000), text("x")),
      ]),
    ]),
    createSlide("B", [createTextBox("b1", createFrame(0, 0, 1000000, 1000000), text("b"))]),
  );
  return new Editor(deck);
}
const decks = (editor: Editor): CanvasDecks => ({
  shown: editor.deck,
  document: editor.deck,
});
/** Applies a transition and normalizes, as the canvas does after every change. */
const step = (editor: Editor, model: CanvasModel, transition: (model: CanvasModel, deck: Deck) => CanvasModel) => {
  const next = transition(model, decks(editor).shown);
  return normalize(next, decks(editor));
};
const settle = (editor: Editor, model: CanvasModel) => normalize(model, decks(editor));
const transact = (editor: Editor, operations: Operation[]) => {
  const result = editor.transact({ operations });
  if (!result.ok) throw new Error(result.errors.map((e) => e.message).join(" / "));
};
const cellIds = (editor: Editor) => {
  const table = editor.deck.slides[0]!.elements.find((el) => el.id === "table");
  return table?.type === "table" ? table.cells.map((c) => c.id) : [];
};

describe("normalize", () => {
  it("keeps the shown slide by id when slides move, and moves next to it when it is deleted", () => {
    const editor = sampleEditor();
    let model = step(editor, initialModel(editor.deck), (m, deck) => selectSlide(m, deck, 1));
    expect([model.slideId, model.slideIndex]).toEqual(["B", 1]);
    transact(editor, [{ type: "moveSlide", slideId: "B", index: 0 }]);
    model = settle(editor, model);
    expect([model.slideId, model.slideIndex]).toEqual(["B", 0]);
    transact(editor, [{ type: "deleteSlide", slideId: "B" }]);
    model = settle(editor, model);
    expect([model.slideId, model.slideIndex]).toEqual(["A", 0]);
    expect([...model.slides.selected]).toEqual(["A"]);
  });

  it("returns the same object when nothing changes", () => {
    const editor = sampleEditor();
    const model = step(editor, initialModel(editor.deck), (m, deck) => selectElements(m, deck, ["t"]));
    expect(settle(editor, model)).toBe(model);
  });

  it("drops a selected element that undo moves into a group", () => {
    const editor = sampleEditor();
    let model = step(editor, initialModel(editor.deck), (m, deck) => selectElements(m, deck, ["g1"]));
    expect(model.elements.ids).toEqual(["g1"]);
    expect(model.elements.parents.get("g1")).toBe("g");
    transact(editor, [{ type: "deleteElement", elementId: "g" }]);
    model = settle(editor, model);
    expect(model.elements.ids).toEqual([]);
  });

  it("ends cropping when its image is deleted and does not resume it on undo", () => {
    const editor = sampleEditor();
    let model = step(editor, initialModel(editor.deck), (m, deck) => enterMode(m, deck, { kind: "crop", elementId: "img" }));
    expect(model.mode.kind).toBe("crop");
    transact(editor, [{ type: "deleteElement", elementId: "img" }]);
    model = settle(editor, model);
    expect(model.mode.kind).toBe("select");
    editor.undo();
    model = step(editor, settle(editor, model), (m, deck) => selectElements(m, deck, ["img"]));
    expect(model.mode.kind).toBe("select");
  });

  it("ends text editing in a cell that is deleted, even though the table remains", () => {
    const editor = sampleEditor();
    const [first, , third] = cellIds(editor);
    let model = step(editor, initialModel(editor.deck), (m, deck) =>
      enterMode(m, deck, { kind: "text", elementId: "table", cellId: third! }),
    );
    expect(model.mode).toMatchObject({ kind: "text", cellId: third });
    const table = editor.deck.slides[0]!.elements.find((el) => el.id === "table")!;
    if (table.type !== "table") throw new Error("table");
    transact(editor, [
      {
        type: "setElementProps",
        elementId: "table",
        props: { rows: table.rows.slice(0, 1), cells: table.cells.filter((c) => c.row === 0), frame: { ...table.frame, cy: 500000 } },
      },
    ]);
    model = settle(editor, model);
    expect(model.mode.kind).toBe("select");
    expect(model.elements.ids).toEqual(["table"]);
    expect(model.cells).toEqual({ tableId: "table", anchor: first, focus: first });
  });
});

describe("modes", () => {
  it("leaves text editing when another element is selected", () => {
    const editor = sampleEditor();
    let model = step(editor, initialModel(editor.deck), (m, deck) => enterMode(m, deck, { kind: "text", elementId: "t" }));
    model = step(editor, model, (m, deck) => selectElements(m, deck, ["t"]));
    expect(model.mode.kind).toBe("text");
    model = step(editor, model, (m, deck) => selectElements(m, deck, ["img"]));
    expect(model.mode.kind).toBe("select");
    expect(model.elements.ids).toEqual(["img"]);
  });

  it("replaces one mode with another and numbers each session", () => {
    const editor = sampleEditor();
    let model = step(editor, initialModel(editor.deck), (m, deck) => enterMode(m, deck, { kind: "crop", elementId: "img" }));
    const crop = model.mode;
    model = step(editor, model, (m, deck) => enterMode(m, deck, { kind: "text", elementId: "t" }));
    expect(model.mode).toMatchObject({ kind: "text", elementId: "t" });
    model = step(editor, model, (m) => exitMode(m));
    model = step(editor, model, (m, deck) => enterMode(m, deck, { kind: "crop", elementId: "img" }));
    expect(model.mode).toMatchObject({ kind: "crop", elementId: "img" });
    expect(model.mode).not.toEqual(crop);
  });

  it("ends drawing when the selection or the slide changes, and not for other changes", () => {
    const editor = sampleEditor();
    const drawing = (m: CanvasModel) => step(editor, m, (model, deck) => enterMode(model, deck, { kind: "draw", slideId: model.slideId }));
    let model = drawing(initialModel(editor.deck));
    transact(editor, [{ type: "setSlideProps", slideId: "B", props: { notes: "agent" } }]);
    model = settle(editor, model);
    expect(model.mode).toMatchObject({ kind: "draw", slideId: "A" });
    expect(step(editor, model, (m, deck) => selectElements(m, deck, ["t"])).mode.kind).toBe("select");
    expect(step(editor, model, (m, deck) => selectSlide(m, deck, 0)).mode.kind).toBe("select");
  });

  it("keeps the format brush across slides and with text editing, and clears it for other modes", () => {
    const editor = sampleEditor();
    let model = step(editor, initialModel(editor.deck), (m) => setBrush(m, "sticky"));
    model = step(editor, model, (m, deck) => selectSlide(m, deck, 1));
    expect(model.brush).toBe("sticky");
    model = step(editor, model, (m, deck) => enterMode(m, deck, { kind: "text", elementId: "b1" }));
    expect(model.brush).toBe("sticky");
    model = step(editor, model, (m, deck) => selectSlide(m, deck, 0));
    model = step(editor, model, (m, deck) => enterMode(m, deck, { kind: "crop", elementId: "img" }));
    expect(model.brush).toBeNull();
  });

  it("selects the table of a cell range", () => {
    const editor = sampleEditor();
    const [first, second] = cellIds(editor);
    let model = step(editor, initialModel(editor.deck), (m, deck) => enterMode(m, deck, { kind: "text", elementId: "t" }));
    model = step(editor, model, (m, deck) => selectCells(m, deck, { tableId: "table", anchor: first!, focus: second! }));
    expect(model.elements.ids).toEqual(["table"]);
    expect(model.mode.kind).toBe("select");
    expect(model.cells).toEqual({ tableId: "table", anchor: first, focus: second });
  });
});

describe("openDocument", () => {
  it("starts a new document at its first slide and keeps the view of an updated one", () => {
    const editor = sampleEditor();
    let model = step(editor, initialModel(editor.deck), (m, deck) => selectSlide(m, deck, 1));
    model = step(editor, model, (m) => setBrush(m, "sticky"));
    model = step(editor, model, (m, deck) => enterMode(m, deck, { kind: "text", elementId: "b1" }));
    const kept = step(editor, model, (m, deck) => openDocument(m, deck, true, true));
    expect([kept.slideId, kept.mode.kind, kept.brush]).toEqual(["B", "text", "sticky"]);
    expect(step(editor, model, (m, deck) => openDocument(m, deck, true)).mode.kind).toBe("select");
    const fresh = step(editor, model, (m, deck) => openDocument(m, deck, false));
    expect([fresh.slideId, fresh.mode.kind, fresh.brush, fresh.sessions]).toEqual(["A", "select", null, model.sessions]);
  });
});

/** A small deterministic generator, so that a failing sequence can be replayed. */
function random(seed: number) {
  let state = seed;
  const next = () => {
    state = (state * 1103515245 + 12345) % 2147483648;
    return state / 2147483648;
  };
  return { next, pick: <T>(items: readonly T[]): T | undefined => items[Math.floor(next() * items.length)] };
}

function checkInvariants(editor: Editor, model: CanvasModel): void {
  const { shown, document } = decks(editor);
  expect(model.slideId).toBe(shown.slides[model.slideIndex]?.id ?? null);
  const { visible, parents } = slideElements(shown, shown.slides[model.slideIndex]);
  for (const id of model.elements.ids) {
    expect(visible.has(id)).toBe(true);
    expect(parents.get(id)).toBe(model.elements.parents.get(id));
  }
  if (model.cells) expect(model.elements.ids).toContain(model.cells.tableId);
  if (model.mode.kind === "text" || model.mode.kind === "crop" || model.mode.kind === "vertices" || model.mode.kind === "custom")
    expect(model.elements.ids).toEqual([model.mode.elementId]);
  if (model.brush) expect(["select", "text"]).toContain(model.mode.kind);
  for (const id of model.slides.selected) expect(document.slides.some((s) => s.id === id)).toBe(true);
  if (model.slides.anchor !== undefined) expect(document.slides.some((s) => s.id === model.slides.anchor)).toBe(true);
  expect(normalize(model, decks(editor))).toBe(model);
}

describe("random sequences of transitions and document changes", () => {
  it.each([1, 2, 3, 4, 5, 6, 7, 8])("keep the state consistent (seed %i)", (seed) => {
    const editor = sampleEditor();
    const r = random(seed);
    let model = initialModel(editor.deck);
    let slides = 0;
    for (let i = 0; i < 120; i++) {
      const deck = decks(editor).shown;
      const ids = [...slideElements(deck, deck.slides[model.slideIndex]).visible.keys()];
      const id = r.pick(ids);
      const action = Math.floor(r.next() * 11);
      if (action === 0)
        model = step(editor, model, (m, d) =>
          selectElements(
            m,
            d,
            ids.filter(() => r.next() < 0.4),
          ),
        );
      else if (action === 1) model = step(editor, model, (m, d) => selectSlide(m, d, Math.floor(r.next() * (d.slides.length + 1)) - 1));
      else if (action === 2 && id)
        model = step(editor, model, (m, d) => enterMode(m, d, { kind: r.pick(["crop", "vertices", "custom"] as const)!, elementId: id }));
      else if (action === 3 && id) model = step(editor, model, (m, d) => enterMode(m, d, { kind: "text", elementId: id }));
      else if (action === 4) model = step(editor, model, (m, d) => enterMode(m, d, { kind: "draw", slideId: m.slideId }));
      else if (action === 5) model = step(editor, model, (m) => exitMode(m));
      else if (action === 6) model = step(editor, model, (m) => setBrush(m, r.pick(["once", "sticky", null] as const)!));
      else if (action === 7 && editor.deck.slides[model.slideIndex]?.elements.length) {
        // A group keeps at least two children, so delete elements at the top of the slide only.
        transact(editor, [{ type: "deleteElement", elementId: r.pick(editor.deck.slides[model.slideIndex]!.elements)!.id }]);
        model = settle(editor, model);
      } else if (action === 8 && editor.deck.slides.length > 1) {
        transact(editor, [{ type: "deleteSlide", slideId: r.pick(editor.deck.slides)!.id }]);
        model = settle(editor, model);
      } else if (action === 9) {
        transact(editor, [
          {
            type: "insertSlide",
            index: 0,
            slide: createSlide(`s${slides++}`, [createTextBox(`e${i}`, createFrame(0, 0, 100, 100), text("e"))]),
          },
        ]);
        model = settle(editor, model);
      } else if (action === 10) {
        if (r.next() < 0.5) editor.undo();
        else editor.redo();
        model = settle(editor, model);
      }
      checkInvariants(editor, model);
    }
  });
});

describe("stepping out and to the element beside", () => {
  it("goes back one step at a time: text, cell, table, nothing", () => {
    const editor = sampleEditor();
    const table = editor.deck.slides[0]!.elements[2]!;
    const cellId = table.type === "table" ? table.cells[1]!.id : "";
    let model = step(editor, initialModel(editor.deck), (m, deck) => enterMode(m, deck, { kind: "text", elementId: "table", cellId }));
    model = step(editor, model, (m) => setBrush(m, "sticky"));
    const seen = [];
    for (let i = 0; i < 6; i++) {
      seen.push([model.mode.kind, model.brush, model.cells?.focus ?? null, model.elements.ids.join()]);
      model = step(editor, model, stepOut);
    }
    expect(seen).toEqual([
      ["text", "sticky", cellId, "table"],
      ["select", "sticky", cellId, "table"],
      ["select", null, cellId, "table"],
      ["select", null, null, "table"],
      ["select", null, null, ""],
      ["select", null, null, ""],
    ]);
    expect(stepOut(model, editor.deck)).toBe(model);
  });

  it("goes from a child to its group, whatever the depth", () => {
    const deck = createDeck();
    const inner = createGroup("inner", [
      createShape("a", "rect", createFrame(0, 0, 10, 10)),
      createShape("b", "rect", createFrame(0, 0, 10, 10)),
    ]);
    deck.slides.push(createSlide("A", [createGroup("outer", [inner, createShape("c", "rect", createFrame(0, 0, 10, 10))])]));
    const editor = new Editor(deck);
    let model = step(editor, initialModel(deck), (m, d) => selectElements(m, d, ["a", "b"]));
    expect(openGroup(model)).toBe("inner");
    model = step(editor, model, stepOut);
    expect([model.elements.ids, openGroup(model)]).toEqual([["inner"], "outer"]);
    model = step(editor, model, stepOut);
    expect([model.elements.ids, openGroup(model)]).toEqual([["outer"], undefined]);
    expect(step(editor, model, stepOut).elements.ids).toEqual([]);
  });

  it("finds the next element among those beside the selected ones, and none past the last", () => {
    const editor = sampleEditor();
    const beside = (ids: string[], direction: 1 | -1) =>
      elementBeside(selectElements(initialModel(editor.deck), editor.deck, ids), editor.deck, direction);
    expect([beside([], 1), beside([], -1)]).toEqual(["img", "g"]);
    expect([beside(["img"], 1), beside(["img"], -1)]).toEqual(["t", undefined]);
    expect([beside(["g"], 1), beside(["g"], -1)]).toEqual([undefined, "table"]);
    expect([beside(["img", "t"], 1), beside(["t", "table"], -1)]).toEqual(["table", "img"]);
    expect([beside(["g1"], 1), beside(["g2"], 1), beside(["g1"], -1)]).toEqual(["g2", undefined, undefined]);
  });
});
