// What rebasing a proposal promises. A proposal is a list of operations written for an earlier version of a document,
// its base version. Editor.propose rebases it onto the latest version and Editor.accept commits it.
//
// Terms:
// - Concurrent changes: every operation committed after the base version, by people, by other accepted proposals or
//   by automatic fixes. Rebasing does not look at their origin.
// - Target: the unit that rebasing compares and that a conflict names.
//   - An element, with everything in it: its properties, text, table cells, metadata, its place (the group or slide
//     that holds it) and the images it shows. The children of a group are elements of their own.
//   - A slide, with its own properties such as its background, notes and flow layout, but not its elements.
//   - Each setting of the deck, such as its theme or page numbering. An asset. A section.
//   - The order of the slides, and the order of the elements in each slide or group. It changes when two of its
//     members change places, not when a member is added or removed. The members that changed place change too: the
//     fewest that leave the others in their order, and of two that swap places, both.
// - Changed: a target whose value differs between the base version and another document. Values are compared, not
//   operations, so a change that was undone does not count.
//
// The rule: a proposal conflicts when it changes a target that was changed concurrently, even to the same value.
// A merge must also preserve both sides' changes. Insertions and moves must fit between all surviving
// predecessors and successors. Moves that left the document unchanged at their step are skipped.
//
// On a conflict nothing is merged. propose returns a conflict for each target that both changed, and accept refuses
// the proposal. Its author makes a new proposal from the latest version.
//
// Each describe block states one promise. proposal-property.integration.test.ts and
// proposal-values.integration.test.ts check them on random edits, and the rebase*.test.ts files hold more examples.

import {
  addConnector,
  createEmptyDeck,
  createFrame,
  createGroup,
  createImage,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  type Deck,
  deleteText,
  Editor,
  type Fill,
  type GroupElement,
  groupElements,
  insertText,
  locateElement,
  mergeTableCells,
  moveBy,
  type Operation,
  type Proposal,
  type ShapeElement,
  setPageNumbering,
  ungroupElements,
} from "@ptica/core/app-api";
import { describe, expect, it } from "vitest";

const shape = (id: string) => createShape(id, "rect", createFrame(0, 0, 1000, 1000));
const paragraphs = (text: string) => [createParagraph([createTextRun(text)])];
const imageFill: Fill = { kind: "image", assetId: "img", crop: { left: 0, top: 0, right: 0, bottom: 0 } };

function sampleDeck(): Deck {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "img", kind: "image", mimeType: "image/png", uri: "memory:img", pixelWidth: 10, pixelHeight: 10 });
  deck.slides.push(
    createSlide("s", [
      shape("a"),
      shape("b"),
      createTextBox("t", createFrame(0, 2000, 5000, 1000), createTextBody(paragraphs("Hello world"))),
      createGroup("g", [shape("g1"), shape("g2")]),
      createTable("tbl", createFrame(0, 4000, 4000, 2000), 2, 2),
    ]),
    createSlide("s2"),
  );
  return deck;
}

/** Commits the concurrent changes after the current version, then proposes operations written for that version. */
function stale(editor: Editor, proposal: Operation[], concurrent: Operation[]): Proposal {
  const baseVersion = editor.version;
  expect(editor.transact({ operations: concurrent }).ok).toBe(true);
  return editor.propose({ baseVersion, operations: proposal });
}

const codes = (proposal: Proposal) => proposal.conflicts.map((c) => c.code);
const text = (editor: Editor) =>
  (locateElement(editor.deck, "t")!.element as ShapeElement)
    .text!.paragraphs.flatMap((p) => p.inlines.map((i) => ("text" in i ? i.text : "")))
    .join("");
const rename = (elementId: string, name: string): Operation => ({ type: "setElementProps", elementId, props: { name } });
const fill = (elementId: string, value: string): Operation => ({
  type: "setElementProps",
  elementId,
  props: { fill: { kind: "solid", color: { kind: "rgb", value } } },
});
const move = (elementId: string, slideId: string, index: number, parentId: string | null = null): Operation => ({
  type: "moveElement",
  elementId,
  slideId,
  parentId,
  index,
});
const replacedImage: Operation[] = [
  { type: "deleteAsset", assetId: "img" },
  {
    type: "insertAsset",
    index: 0,
    asset: { id: "img", kind: "image", mimeType: "image/png", uri: "memory:other", pixelWidth: 10, pixelHeight: 10 },
  },
];
/** sampleDeck with a in a flow layout of its slide, and b filled with the image. */
function arranged(): Deck {
  const deck = sampleDeck();
  const slide = deck.slides[0]!;
  slide.layout = { type: "rows", gap: 0, padding: 0, children: [{ type: "element", elementId: "a" }] };
  slide.elements[1] = { ...(slide.elements[1] as ShapeElement), fill: imageFill };
  return deck;
}

describe("1. A proposal is accepted whole or not at all", () => {
  it("leaves the document and its version unchanged when one operation conflicts", () => {
    const editor = new Editor(sampleDeck());
    const proposal = stale(editor, [rename("a", "Proposed"), ...moveBy(editor.deck, ["b"], 10, 0)], moveBy(editor.deck, ["b"], 0, 10));
    const before = editor.deck;
    const version = editor.version;
    expect(codes(proposal)).toEqual(["concurrent-edit"]);
    expect(editor.accept(proposal)).toMatchObject({ ok: false, errors: [{ code: "concurrent-edit" }] });
    expect(editor.deck).toBe(before);
    expect(editor.version).toBe(version);
  });

  it("commits an accepted proposal as one history entry that undo restores", () => {
    const editor = new Editor(sampleDeck());
    const proposal = stale(
      editor,
      [rename("a", "Proposed"), rename("b", "Proposed")],
      insertText(editor.deck, { elementId: "t" }, 0, ">> "),
    );
    const before = editor.deck;
    expect(editor.accept(proposal).ok).toBe(true);
    expect(editor.undo()?.ok).toBe(true);
    expect(editor.deck).toStrictEqual(before);
  });
});

describe("2. A proposal conflicts when it changes a target that was changed concurrently", () => {
  it.each<[string, (deck: Deck) => Operation[], (deck: Deck) => Operation[]]>([
    // An element is one target, whatever part of it each side changed.
    ["the same property of an element", (d) => moveBy(d, ["b"], 10, 0), (d) => moveBy(d, ["b"], 0, 10)],
    ["different properties of an element", () => [fill("a", "FF0000")], (d) => moveBy(d, ["a"], 0, 10)],
    [
      "different places in the text of an element",
      (d) => deleteText(d, { elementId: "t" }, 6, 11),
      (d) => insertText(d, { elementId: "t" }, 0, ">> "),
    ],
    ["the text and the name of an element", (d) => insertText(d, { elementId: "t" }, 0, "X"), () => [rename("t", "Title")]],
    [
      "different cells of a table",
      () => [{ type: "replaceText", elementId: "tbl", cellId: "tbl.r0c0", from: 0, to: 0, paragraphs: paragraphs("x") }],
      () => [{ type: "replaceText", elementId: "tbl", cellId: "tbl.r1c1", from: 0, to: 0, paragraphs: paragraphs("y") }],
    ],
    [
      "the cells and the name of a table",
      (d) => mergeTableCells(d, "tbl", { row: 0, column: 0, rowSpan: 1, columnSpan: 2 }),
      () => [rename("tbl", "Edited")],
    ],
    // Deleting an element, or the group or slide that holds it, changes it.
    ["an element that the proposal deletes", () => [{ type: "deleteElement", elementId: "a" }], () => [rename("a", "Edited")]],
    ["a child of a group that the proposal deletes", () => [{ type: "deleteElement", elementId: "g" }], () => [rename("g1", "Edited")]],
    [
      "a child that a person moved out of a group that the proposal deletes",
      () => [{ type: "deleteElement", elementId: "g" }],
      () => [move("g1", "s", 0)],
    ],
    [
      "an element that a person added to a slide that the proposal deletes",
      () => [{ type: "deleteSlide", slideId: "s2" }],
      () => [{ type: "insertElement", slideId: "s2", parentId: null, index: 0, element: shape("new") }],
    ],
    // A stale copy of a group's children or of a text writes the values of the base version back.
    [
      "a child of a group whose child list the proposal replaces",
      (d) => [{ type: "setElementProps", elementId: "g", props: { children: (locateElement(d, "g")!.element as GroupElement).children } }],
      () => [rename("g1", "Edited")],
    ],
    // The place of an element is part of it. Grouping moves elements into a group.
    ["the place of an element", () => [move("a", "s", 2)], (d) => groupElements(d, ["a", "b"], "new")],
    // Moving an element out of a flow layout changes the layout, which is part of the slide.
    [
      "the flow layout of a slide",
      (d) => moveBy(d, ["a"], 10, 0),
      (d) => [{ type: "setSlideProps", slideId: "s", props: { layout: { ...d.slides[0]!.layout!, gap: 100 } } }],
    ],
    [
      "different properties of a slide",
      () => [{ type: "setSlideProps", slideId: "s", props: { notes: "Say hello" } }],
      () => [{ type: "setSlideProps", slideId: "s", props: { hidden: true } }],
    ],
    // The images an element shows are part of it.
    ["an element whose image was replaced", () => [rename("b", "Proposed")], () => replacedImage],
    ["the order of the elements in a slide", () => [move("a", "s", 4)], () => [move("b", "s", 4)]],
    // Moving an element among its siblings, such as bringing it to the front, changes it.
    ["an element that a person brought to the front", () => [{ type: "deleteElement", elementId: "a" }], () => [move("a", "s", 4)]],
    ["an element that the proposal brought to the front", () => [move("a", "s", 4)], () => [rename("a", "Edited")]],
    ["either of two elements that a person swapped", () => [{ type: "deleteElement", elementId: "a" }], () => [move("b", "s", 0)]],
    [
      "a slide that a person moved",
      () => [{ type: "setSlideProps", slideId: "s", props: { notes: "Say hello" } }],
      () => [{ type: "moveSlide", slideId: "s2", index: 0 }],
    ],
    // Rebasing does not look for changes that both made alike.
    ["the same change to an element", () => [rename("a", "Same")], () => [rename("a", "Same")]],
  ])("conflicts on %s", (_, proposal, concurrent) => {
    const editor = new Editor(arranged());
    expect(codes(stale(editor, proposal(editor.deck), concurrent(editor.deck)))).toEqual(["concurrent-edit"]);
  });

  it("conflicts on the order of the slides", () => {
    const deck = createEmptyDeck();
    deck.slides.push(createSlide("a"), createSlide("b"), createSlide("c"));
    const editor = new Editor(deck);
    const proposal = stale(editor, [{ type: "moveSlide", slideId: "a", index: 2 }], [{ type: "moveSlide", slideId: "c", index: 0 }]);
    expect(proposal.conflicts.map((c) => [c.code, c.target])).toEqual([["concurrent-edit", "order:"]]);
  });

  it.each<[string, (deck: Deck) => Operation[], (deck: Deck) => Operation[]]>([
    ["changes an element that was deleted", (d) => moveBy(d, ["a"], 10, 0), () => [{ type: "deleteElement", elementId: "a" }]],
    [
      "deletes an element that was deleted",
      () => [{ type: "deleteElement", elementId: "a" }],
      () => [{ type: "deleteElement", elementId: "a" }],
    ],
    ["brings an element to the front that was deleted", () => [move("a", "s", 4)], () => [{ type: "deleteElement", elementId: "a" }]],
    [
      "puts an element into a group that was deleted",
      () => [{ type: "insertElement", slideId: "s", parentId: "g", index: 0, element: shape("new") }],
      () => [{ type: "deleteElement", elementId: "g" }],
    ],
    [
      "uses an asset that was deleted",
      () => [{ type: "setElementProps", elementId: "a", props: { fill: imageFill } }],
      () => [{ type: "deleteAsset", assetId: "img" }],
    ],
  ])("reports a target that was deleted when a proposal %s", (_, proposal, concurrent) => {
    const editor = new Editor(sampleDeck());
    expect(codes(stale(editor, proposal(editor.deck), concurrent(editor.deck)))).toEqual(["target-deleted"]);
  });

  it.each<[string, (deck: Deck) => Operation[], (deck: Deck) => Operation[]]>([
    // The element that started to use the asset would show nothing.
    [
      "deletes an asset that a person started to use",
      () => [{ type: "deleteAsset", assetId: "img" }],
      () => [{ type: "setElementProps", elementId: "a", props: { fill: imageFill } }],
    ],
    // A group needs a child.
    [
      "removes the last child of a group that a person removed the other child from",
      () => [{ type: "deleteElement", elementId: "g1" }],
      () => [{ type: "deleteElement", elementId: "g2" }],
    ],
  ])("conflicts when a proposal %s, since the merged document would lose a change or be invalid", (_, proposal, concurrent) => {
    const editor = new Editor(sampleDeck());
    expect(codes(stale(editor, proposal(editor.deck), concurrent(editor.deck)))).toEqual(["concurrent-edit"]);
  });

  it("names each target that both changed, with the operation of the proposal that changed it", () => {
    const editor = new Editor(sampleDeck());
    expect(editor.transact({ operations: [rename("t", "Title")] }).ok).toBe(true);
    const proposal = stale(
      editor,
      [rename("b", "Proposed"), ...insertText(editor.deck, { elementId: "t" }, 0, "X"), fill("a", "FF0000")],
      [...insertText(editor.deck, { elementId: "t" }, 11, "!"), fill("a", "00FF00")],
    );
    expect(proposal.conflicts).toEqual([
      { index: 1, code: "concurrent-edit", target: "element:t", message: "Element t (Title) was changed concurrently." },
      { index: 2, code: "concurrent-edit", target: "element:a", message: "Element a (Shape a) was changed concurrently." },
    ]);
  });
});

describe("3. Otherwise it merges, and the accepted document has the changes of both sides", () => {
  it.each<[string, (deck: Deck) => Operation[], (deck: Deck) => Operation[]]>([
    ["changes different elements", () => [fill("a", "FF0000")], (d) => moveBy(d, ["b"], 0, 10)],
    ["changes an element in a slide whose elements a person reordered", () => [fill("a", "FF0000")], () => [move("tbl", "s", 0)]],
    ["reorders the elements of a slide where a person changed an element", () => [move("tbl", "s", 0)], () => [fill("a", "FF0000")]],
    [
      "adds an element to a slide that a person added another element to",
      () => [{ type: "insertElement", slideId: "s", parentId: null, index: 0, element: shape("p") }],
      () => [{ type: "insertElement", slideId: "s", parentId: null, index: 2, element: shape("u") }],
    ],
    [
      "deletes an element of a slide whose elements a person reordered",
      () => [{ type: "deleteElement", elementId: "a" }],
      () => [move("b", "s", 3)],
    ],
    [
      "puts an element into a group that a person moved",
      () => [{ type: "insertElement", slideId: "s", parentId: "g", index: 0, element: shape("p") }],
      () => [move("g", "s", 0)],
    ],
    [
      "changes a slide whose elements a person changed",
      () => [{ type: "setSlideProps", slideId: "s", props: { notes: "Say hello" } }],
      () => [fill("a", "FF0000")],
    ],
    ["changes a setting of the deck", (d) => setPageNumbering(d, { enabled: true }), () => [fill("a", "FF0000")]],
  ])("merges a proposal that %s", (_, proposal, concurrent) => {
    const editor = new Editor(sampleDeck());
    const base = editor.deck;
    const operations = proposal(base);
    const author = new Editor(base);
    expect(author.transact({ operations }).ok).toBe(true);
    const pending = stale(editor, operations, concurrent(base));
    expect(pending.conflicts).toEqual([]);
    const latest = editor.deck;
    expect(editor.accept(pending).ok).toBe(true);
    // Each element is as the side that changed it left it.
    const own = (deck: Deck, id: string) => {
      const element = locateElement(deck, id)?.element;
      return element && { ...element, children: undefined };
    };
    const ids = [base, latest, author.deck].flatMap((deck) =>
      deck.slides.flatMap((slide) =>
        slide.elements.flatMap(function all(el): string[] {
          return [el.id, ...(el.type === "group" ? el.children.flatMap(all) : [])];
        }),
      ),
    );
    for (const id of new Set(ids)) {
      const side = JSON.stringify(own(author.deck, id)) === JSON.stringify(own(base, id)) ? latest : author.deck;
      expect(own(editor.deck, id), id).toEqual(own(side, id));
    }
  });

  it("merges after a concurrent change was undone", () => {
    const editor = new Editor(sampleDeck());
    const baseVersion = editor.version;
    const operations = moveBy(editor.deck, ["a"], 10, 0);
    expect(editor.transact({ operations: moveBy(editor.deck, ["a"], 0, 10) }).ok).toBe(true);
    expect(editor.undo()?.ok).toBe(true);
    expect(editor.accept(editor.propose({ baseVersion, operations })).ok).toBe(true);
  });

  it("keeps the order a person gave the elements of a slide, with the proposal's deletion", () => {
    const editor = new Editor(sampleDeck());
    expect(editor.accept(stale(editor, [{ type: "deleteElement", elementId: "a" }], [move("b", "s", 3)])).ok).toBe(true);
    expect(editor.deck.slides[0]!.elements.map((el) => el.id)).toEqual(["t", "g", "b", "tbl"]);
  });
});

describe("4. Rebasing changes only where an insertion or a move goes among siblings", () => {
  const ids = (editor: Editor) => editor.deck.slides[0]!.elements.map((el) => el.id);
  const insert = (id: string, index: number): Operation => ({
    type: "insertElement",
    slideId: "s",
    parentId: null,
    index,
    element: shape(id),
  });

  it("keeps an insertion before the sibling that followed it at the base version", () => {
    const editor = new Editor(sampleDeck());
    // Between a and b. A concurrent insertion at the back shifts the index by one.
    expect(editor.accept(stale(editor, [insert("x", 1)], [insert("u", 0)])).ok).toBe(true);
    expect(ids(editor).slice(0, 4)).toEqual(["u", "a", "x", "b"]);
  });

  it("goes before the next remaining sibling when that sibling was deleted", () => {
    const editor = new Editor(sampleDeck());
    expect(editor.accept(stale(editor, [insert("x", 1)], [{ type: "deleteElement", elementId: "b" }])).ok).toBe(true);
    expect(ids(editor).slice(0, 3)).toEqual(["a", "x", "t"]);
  });

  it("puts a concurrent insertion at the same place first", () => {
    const editor = new Editor(sampleDeck());
    const last = editor.deck.slides[0]!.elements.length;
    expect(editor.accept(stale(editor, [insert("x", last)], [insert("u", last)])).ok).toBe(true);
    expect(ids(editor).slice(-2)).toEqual(["u", "x"]);
  });

  it("keeps a new first element before all surviving siblings when the old first element moves", () => {
    const editor = new Editor(sampleDeck());
    expect(editor.accept(stale(editor, [insert("x", 0)], [move("a", "s", 4)])).ok).toBe(true);
    expect(ids(editor)).toEqual(["x", "b", "t", "g", "tbl", "a"]);
  });

  it("rejects an insertion when its neighbors cross", () => {
    const editor = new Editor(sampleDeck());
    const proposal = stale(editor, [rename("t", "Title"), insert("x", 1)], [move("a", "s", 1)]);
    expect(proposal.conflicts).toMatchObject([{ index: 1, code: "concurrent-edit", target: "order:s" }]);
    expect(editor.accept(proposal)).toMatchObject({ ok: false, errors: [{ code: "concurrent-edit" }] });
    expect(ids(editor)).toEqual(["b", "a", "t", "g", "tbl"]);
  });

  it("keeps ungrouped children before all the siblings that followed the group", () => {
    const deck = sampleDeck();
    const elements = deck.slides[0]!.elements;
    elements.unshift(...elements.splice(3, 1));
    const editor = new Editor(deck);
    const proposal = stale(editor, ungroupElements(editor.deck, ["g"]), [move("a", "s", 2)]);
    expect(editor.accept(proposal).ok).toBe(true);
    expect(ids(editor)).toEqual(["g1", "g2", "b", "a", "t", "tbl"]);
  });

  it("keeps a new slide first when the original first slide moves to the end", () => {
    const editor = new Editor(sampleDeck());
    const proposal = stale(
      editor,
      [{ type: "insertSlide", slide: createSlide("x"), index: 0 }],
      [{ type: "moveSlide", slideId: "s", index: 1 }],
    );
    expect(editor.accept(proposal).ok).toBe(true);
    expect(editor.deck.slides.map((slide) => slide.id)).toEqual(["x", "s2", "s"]);
  });

  it("ignores moves that did nothing at their own step, even after a concurrent insertion", () => {
    const editor = new Editor(sampleDeck());
    const proposal = stale(
      editor,
      [rename("t", "Title"), move("a", "s", 0), { type: "moveSlide", slideId: "s", index: 0 }],
      [insert("x", 1), { type: "insertSlide", slide: createSlide("new"), index: 1 }],
    );
    expect(editor.accept(proposal).ok).toBe(true);
    expect(editor.deck.slides.map((slide) => slide.id)).toEqual(["s", "new", "s2"]);
    expect(ids(editor)).toEqual(["a", "x", "b", "t", "g", "tbl"]);
    expect(locateElement(editor.deck, "t")!.element.name).toBe("Title");
  });

  it("applies offsets in a text as written, since nobody else changed that element", () => {
    const editor = new Editor(sampleDeck());
    const proposal = stale(editor, insertText(editor.deck, { elementId: "t" }, 11, "!"), [rename("b", "Edited")]);
    expect(editor.accept(proposal).ok).toBe(true);
    expect(text(editor)).toBe("Hello world!");
  });
});

describe("5. Accepting commits the preview", () => {
  it("commits the preview when the document has not changed since propose", () => {
    const editor = new Editor(sampleDeck());
    const proposal = stale(editor, [rename("a", "Proposed")], [rename("b", "Edited")]);
    expect(editor.accept(proposal).ok).toBe(true);
    expect(editor.deck).toEqual(proposal.preview);
  });

  it("rebases again when the document changed after propose", () => {
    const editor = new Editor(sampleDeck());
    const proposal = editor.propose({ baseVersion: editor.version, operations: moveBy(editor.deck, ["a"], 10, 0) });
    expect(proposal.conflicts).toEqual([]);
    expect(editor.transact({ operations: moveBy(editor.deck, ["a"], 0, 10) }).ok).toBe(true);
    const result = editor.accept(proposal);
    expect(result).toMatchObject({ ok: false, errors: [{ code: "concurrent-edit" }] });
    if (!result.ok) expect(result.errors.map((e) => e.code)).toEqual(["concurrent-edit"]);
  });
});

describe("6. Only the values of the document decide", () => {
  const regroup = (editor: Editor) => {
    expect(editor.transact({ operations: groupElements(editor.deck, ["a", "t"], "new") }).ok).toBe(true);
    expect(editor.transact({ operations: ungroupElements(editor.deck, ["new"]) }).ok).toBe(true);
  };
  const run = (operations: (deck: Deck) => Operation[]) => (editor: Editor) =>
    expect(editor.transact({ operations: operations(editor.deck) }).ok).toBe(true);
  const renamed = (editor: Editor) => run(() => [rename("b", "Renamed")])(editor);
  it.each<[string, ((editor: Editor) => void)[], (deck: Deck) => Operation[], boolean]>([
    // Grouping a with t and ungrouping them leaves a after b, as moving it there does.
    ["moves an element to the end", [regroup, run(() => [move("a", "s", 1)])], () => [move("a", "s", 4)], false],
    ["changes the element that moved", [regroup, run(() => [move("a", "s", 1)])], () => [fill("a", "FF0000")], false],
    ["changes an element that did not move", [regroup, run(() => [move("a", "s", 1)])], () => [fill("tbl", "FF0000")], true],
    [
      "edits the text of another element",
      [
        renamed,
        run((d) => [
          { type: "deleteElement", elementId: "b" },
          {
            type: "insertElement",
            slideId: "s",
            parentId: null,
            index: 1,
            element: { ...locateElement(d, "b")!.element, name: "Renamed" },
          },
        ]),
        (editor) => {
          run(() => [{ type: "deleteElement", elementId: "b" }])(editor);
          expect(editor.undo()?.ok).toBe(true);
          renamed(editor);
        },
      ],
      (d) => deleteText(d, { elementId: "t" }, 0, 5),
      true,
    ],
  ])("judges a proposal that %s alike after concurrent changes that end in the same document", (_, histories, proposal, merges) => {
    const ends: Deck[] = [];
    for (const history of histories) {
      const editor = new Editor(sampleDeck());
      const baseVersion = editor.version;
      const operations = proposal(editor.deck);
      history(editor);
      ends.push(editor.deck);
      expect(editor.deck).toEqual(ends[0]);
      expect(editor.propose({ baseVersion, operations }).conflicts.length === 0).toBe(merges);
    }
  });
});

// After rebasing, the editor derives further changes from the latest document: attached shapes and connectors follow,
// and sections, master layouts, page numbers and the host's deriveOperations update. These follow the merged document
// as if the proposal had been written for the latest version, and are not checked against concurrent changes.
// Concurrent changes include what their own edits derived, so a proposal that writes such a target directly conflicts.
describe("Derived changes follow the merged document", () => {
  /** The document that the same operations give when written for the latest version. */
  const asIfWrittenFor = (latest: Deck, operations: (deck: Deck) => Operation[]) => {
    const fresh = new Editor(latest);
    expect(fresh.transact({ operations: operations(fresh.deck) }).ok).toBe(true);
    return fresh.deck;
  };
  const connected = (by: number) => {
    const deck = createEmptyDeck();
    deck.slides.push(createSlide("s", [shape("A"), createShape("B", "rect", createFrame(5000, by, 1000, 1000))]));
    const editor = new Editor(deck);
    expect(editor.transact({ operations: addConnector(editor.deck, "L", "A", "B", "auto") }).ok).toBe(true);
    return editor;
  };

  it("counts the operations that come from the input apart from those derived from them", () => {
    const deck = createEmptyDeck();
    deck.slides.push(createSlide("s1"), createSlide("s2"));
    deck.sections = [{ id: "a", name: "A", slideIds: ["s1", "s2"] }];
    const editor = new Editor(deck);
    const proposal = stale(
      editor,
      [{ type: "insertSlide", index: 1, slide: createSlide("n") }],
      [{ type: "setSlideProps", slideId: "s2", props: { notes: "person" } }],
    );
    // The new slide joins its section, which the editor derives after the input.
    expect(proposal.operations!.map((op) => op.type)).toEqual(["insertSlide", "setDeckProps"]);
    expect(proposal.inputCount).toBe(1);
    expect(editor.propose({ baseVersion: 0, operations: [{ type: "deleteSlide", slideId: "missing" }] }).inputCount).toBe(0);
  });

  it("routes a connector between two shapes that both sides moved", () => {
    const editor = connected(0);
    const proposal = stale(editor, moveBy(editor.deck, ["B"], 0, 3000), moveBy(editor.deck, ["A"], 0, -2000));
    const expected = asIfWrittenFor(editor.deck, (d) => moveBy(d, ["B"], 0, 3000));
    expect(editor.accept(proposal).ok).toBe(true);
    expect(locateElement(editor.deck, "L")!.element).toEqual(locateElement(expected, "L")!.element);
  });

  // Moving an end routes the connector again, which drops an adjusted bend whoever moves it.
  it("routes a connector again over a concurrently adjusted bend, as moving the shape at the latest version does", () => {
    const editor = connected(3000);
    const path = (locateElement(editor.deck, "L")!.element as ShapeElement).connectorPath!;
    const bend = {
      ...path,
      points: path.points.map((p, i) => (i > 0 && i < path.points.length - 1 ? { ...p, x: Math.round(p.x / 2) } : p)),
    };
    const proposal = stale(editor, moveBy(editor.deck, ["B"], 0, 500), [
      { type: "setElementProps", elementId: "L", props: { connectorPath: bend } },
    ]);
    const expected = asIfWrittenFor(editor.deck, (d) => moveBy(d, ["B"], 0, 500));
    expect(editor.accept(proposal).ok).toBe(true);
    expect((locateElement(editor.deck, "L")!.element as ShapeElement).connectorPath).not.toEqual(bend);
    expect(locateElement(editor.deck, "L")!.element).toEqual(locateElement(expected, "L")!.element);
  });

  it("keeps a shape where a person put it on an image that the proposal moves", () => {
    const deck = createEmptyDeck();
    deck.assets.push({ id: "img", kind: "image", mimeType: "image/png", uri: "memory:img", pixelWidth: 10, pixelHeight: 10 });
    const attached = createShape("H", "rect", createFrame(1000, 1000, 1000, 1000));
    attached.attachedTo = { elementId: "I", region: { x: 25000, y: 25000, width: 25000, height: 25000 } };
    deck.slides.push(createSlide("s", [createImage("I", "img", createFrame(0, 0, 4000, 4000)), attached]));
    const editor = new Editor(deck);
    const proposal = stale(editor, moveBy(editor.deck, ["I"], 10000, 0), moveBy(editor.deck, ["H"], 500, 0));
    expect(editor.accept(proposal).ok).toBe(true);
    const frame = (id: string) => (locateElement(editor.deck, id)!.element as ShapeElement).frame;
    expect([frame("H").x - frame("I").x, frame("H").y - frame("I").y]).toEqual([1500, 1000]);
  });

  it("numbers the pages after slides that both sides inserted", () => {
    const deck = createEmptyDeck();
    deck.slides.push(createSlide("a"), createSlide("b"));
    const editor = new Editor(deck);
    expect(editor.transact({ operations: setPageNumbering(editor.deck, { enabled: true }) }).ok).toBe(true);
    const proposal = stale(
      editor,
      [{ type: "insertSlide", index: 1, slide: createSlide("p") }],
      [{ type: "insertSlide", index: 0, slide: createSlide("u") }],
    );
    const expected = asIfWrittenFor(editor.deck, () => [{ type: "insertSlide", index: 2, slide: createSlide("p") }]);
    expect(editor.accept(proposal).ok).toBe(true);
    expect(editor.deck).toEqual(expected);
    expect(editor.deck.slides.map((slide) => slide.id)).toEqual(["u", "a", "p", "b"]);
  });

  it("conflicts when a proposal writes a target that a concurrent edit derived", () => {
    const editor = connected(0);
    const frame = createFrame(1000, 500, 4000, 1);
    const proposal = stale(editor, [{ type: "setElementProps", elementId: "L", props: { frame } }], moveBy(editor.deck, ["A"], 0, -2000));
    expect(codes(proposal)).toEqual(["concurrent-edit"]);
  });
});

describe("Errors are not conflicts", () => {
  it("reports an invalid operation before rebasing", () => {
    const editor = new Editor(sampleDeck());
    const proposal = stale(
      editor,
      [{ type: "setElementProps", elementId: "a", props: { frame: "wide" } } as unknown as Operation],
      [rename("a", "Edited")],
    );
    expect(proposal.conflicts).toEqual([]);
    expect(proposal.errors.map((d) => d.code)).toEqual(["invalid-operation"]);
  });

  it("reports a base version older than the editor's log", () => {
    const editor = new Editor(sampleDeck(), { logLimit: 2 });
    for (let i = 0; i < 4; i++) expect(editor.transact({ operations: moveBy(editor.deck, ["a"], 1, 0) }).ok).toBe(true);
    expect(editor.propose({ baseVersion: 0, operations: [] }).errors.map((e) => e.code)).toEqual(["base-too-old"]);
  });

  it("reports an invalid operation after an operation that conflicts", () => {
    const editor = new Editor(sampleDeck());
    const proposal = stale(
      editor,
      [rename("a", "Proposed"), { type: "replaceText", elementId: "t", from: 0, to: 99, paragraphs: paragraphs("x") }],
      [{ type: "deleteElement", elementId: "a" }],
    );
    expect(proposal.conflicts).toEqual([]);
    expect(proposal.errors.map((e) => [e.code, e.path])).toEqual([["invalid-range", ["operations", 1]]]);
  });
});

// Rebasing does not judge meaning: edits to different targets can still clash on the slide. Inspection and
// diagnostics report that, and the reviewer judges it in the preview. Nor does it make two proposals give the same
// result when accepted in either order, since the editor commits one history in order.
describe("What rebasing does not judge", () => {
  it("merges edits that make two shapes overlap", () => {
    const editor = new Editor(sampleDeck());
    const proposal = stale(editor, moveBy(editor.deck, ["a"], 500, 0), moveBy(editor.deck, ["b"], 600, 0));
    expect(editor.accept(proposal).ok).toBe(true);
  });
});
