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
  enterMode,
  exitMode,
  hideProposal,
  initialModel,
  normalize,
  openDocument,
  selectCells,
  selectElements,
  selectSlide,
  setBrush,
  showProposal,
  slideElements,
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
const decks = (editor: Editor, model: CanvasModel): CanvasDecks => ({
  shown: model.preview?.proposal.proposal.preview ?? editor.deck,
  document: editor.deck,
});
/** Applies a transition and normalizes, as the canvas does after every change. */
const step = (editor: Editor, model: CanvasModel, transition: (model: CanvasModel, deck: Deck) => CanvasModel) => {
  const next = transition(model, decks(editor, model).shown);
  return normalize(next, decks(editor, next));
};
const settle = (editor: Editor, model: CanvasModel) => normalize(model, decks(editor, model));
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

describe("proposals", () => {
  const insertX = (editor: Editor) =>
    editor.propose({ baseVersion: editor.version, operations: [{ type: "insertSlide", index: 0, slide: createSlide("X") }] });

  it("shows the first changed slide and refers to slides of the shown document", () => {
    const editor = sampleEditor();
    let model = step(editor, initialModel(editor.deck), (m, deck) => selectSlide(m, deck, 1));
    model = step(editor, model, (m) => showProposal(m, { id: "p", label: "P", proposal: insertX(editor) }, editor.deck));
    expect([model.slideId, model.slideIndex]).toEqual(["X", 0]);
    model = step(editor, model, (m, deck) => selectSlide(m, deck, m.slideIndex + 1));
    expect([model.slideId, model.slideIndex]).toEqual(["A", 1]);
    expect([...model.slides.selected]).toEqual(["B"]);
  });

  it("returns to the slide and selection from before, even after switching proposals", () => {
    const editor = sampleEditor();
    let model = step(editor, initialModel(editor.deck), (m, deck) => selectElements(m, deck, ["t"]));
    model = step(editor, model, (m) => showProposal(m, { id: "p", label: "P", proposal: insertX(editor) }, editor.deck));
    const notes = editor.propose({
      baseVersion: editor.version,
      operations: [{ type: "setSlideProps", slideId: "B", props: { notes: "x" } }],
    });
    model = step(editor, model, (m) => showProposal(m, { id: "q", label: "Q", proposal: notes }, editor.deck));
    expect(model.slideId).toBe("B");
    model = step(editor, model, (m) => hideProposal(m, false, editor.deck));
    expect([model.slideId, model.elements.ids]).toEqual(["A", ["t"]]);
  });

  it("keeps the shown slide when the same proposal is shown again", () => {
    const editor = sampleEditor();
    let model = step(editor, initialModel(editor.deck), (m) =>
      showProposal(m, { id: "p", label: "P", proposal: insertX(editor) }, editor.deck),
    );
    model = step(editor, model, (m, deck) => selectSlide(m, deck, 2));
    model = step(editor, model, (m) => showProposal(m, { id: "p", label: "P", proposal: insertX(editor) }, editor.deck));
    expect(model.slideId).toBe("B");
  });

  it("stays on the shown slide when asked to", () => {
    const editor = sampleEditor();
    let model = step(editor, initialModel(editor.deck), (m, deck) => selectSlide(m, deck, 1));
    const proposal = insertX(editor);
    model = step(editor, model, (m) => showProposal(m, { id: "p", label: "P", proposal }, editor.deck));
    editor.accept(proposal);
    model = step(editor, model, (m) => hideProposal(m, true, editor.deck));
    expect([model.slideId, model.slideIndex]).toEqual(["X", 0]);
  });

  it("ends modes and the brush while a proposal is shown", () => {
    const editor = sampleEditor();
    let model = step(editor, initialModel(editor.deck), (m) => setBrush(m, "sticky"));
    model = step(editor, model, (m, deck) => enterMode(m, deck, { kind: "text", elementId: "t" }));
    model = step(editor, model, (m) => showProposal(m, { id: "p", label: "P", proposal: insertX(editor) }, editor.deck));
    expect([model.mode.kind, model.brush]).toEqual(["select", null]);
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
  const { shown, document } = decks(editor, model);
  expect(model.slideId).toBe(shown.slides[model.slideIndex]?.id ?? null);
  const { visible, parents } = slideElements(shown, shown.slides[model.slideIndex]);
  for (const id of model.elements.ids) {
    expect(visible.has(id)).toBe(true);
    expect(parents.get(id)).toBe(model.elements.parents.get(id));
  }
  if (model.cells) expect(model.elements.ids).toContain(model.cells.tableId);
  if (model.mode.kind === "text" || model.mode.kind === "crop" || model.mode.kind === "vertices" || model.mode.kind === "custom")
    expect(model.elements.ids).toEqual([model.mode.elementId]);
  if (model.preview) expect([model.mode.kind, model.brush]).toEqual(["select", null]);
  if (model.brush) expect(["select", "text"]).toContain(model.mode.kind);
  if (!model.preview) {
    for (const id of model.slides.selected) expect(document.slides.some((s) => s.id === id)).toBe(true);
    if (model.slides.anchor !== undefined) expect(document.slides.some((s) => s.id === model.slides.anchor)).toBe(true);
  }
  expect(normalize(model, decks(editor, model))).toBe(model);
}

describe("random sequences of transitions and document changes", () => {
  it.each([1, 2, 3, 4, 5, 6, 7, 8])("keep the state consistent (seed %i)", (seed) => {
    const editor = sampleEditor();
    const r = random(seed);
    let model = initialModel(editor.deck);
    let slides = 0;
    for (let i = 0; i < 120; i++) {
      const deck = decks(editor, model).shown;
      const ids = [...slideElements(deck, deck.slides[model.slideIndex]).visible.keys()];
      const id = r.pick(ids);
      const action = Math.floor(r.next() * 13);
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
      else if (action === 7 && !model.preview && editor.deck.slides.length) {
        const proposal = editor.propose({
          baseVersion: editor.version,
          operations: [{ type: "insertSlide", index: Math.floor(r.next() * editor.deck.slides.length), slide: createSlide(`p${i}`) }],
        });
        model = step(editor, model, (m) => showProposal(m, { id: `p${i}`, label: "P", proposal }, editor.deck));
      } else if (action === 8) model = step(editor, model, (m) => hideProposal(m, r.next() < 0.5, editor.deck));
      else if (action === 9 && !model.preview && editor.deck.slides[model.slideIndex]?.elements.length) {
        // A group keeps at least two children, so delete elements at the top of the slide only.
        transact(editor, [{ type: "deleteElement", elementId: r.pick(editor.deck.slides[model.slideIndex]!.elements)!.id }]);
        model = settle(editor, model);
      } else if (action === 10 && !model.preview && editor.deck.slides.length > 1) {
        transact(editor, [{ type: "deleteSlide", slideId: r.pick(editor.deck.slides)!.id }]);
        model = settle(editor, model);
      } else if (action === 11 && !model.preview) {
        transact(editor, [
          {
            type: "insertSlide",
            index: 0,
            slide: createSlide(`s${slides++}`, [createTextBox(`e${i}`, createFrame(0, 0, 100, 100), text("e"))]),
          },
        ]);
        model = settle(editor, model);
      } else if (action === 12 && !model.preview) {
        if (r.next() < 0.5) editor.undo();
        else editor.redo();
        model = settle(editor, model);
      }
      checkInvariants(editor, model);
    }
  });
});
