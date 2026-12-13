// What rebasing a proposal promises. A proposal is a list of operations written for an earlier version of a document,
// its base version. Editor.propose rebases it onto the latest version and Editor.accept commits it.
//
// Terms:
// - Concurrent changes: every operation committed after the base version, by people, by other accepted proposals or
//   by automatic fixes. Rebasing does not look at their origin.
// - Target: one thing a change writes: a property of the deck, a slide, an element, a text body or a paragraph; the
//   metadata of one of them; the existence of a slide, an element or an asset; a position among siblings; a range of
//   characters; a table row or column.
// - Effect: every target that applying an operation changes, including targets it does not name. Changing the frame
//   of an element in a flow layout also changes the slide's layout, which the element leaves.
// - Changed concurrently: a target whose value differs between the base and the latest version. Values are compared,
//   not writes, so a change that was undone does not count.
//
// Each describe block states one promise or rule. it.fails marks where rebase.ts does not keep it yet, so fixing it
// makes the test fail until it.fails becomes it. proposal-property.integration.test.ts checks promises 1 to 3 and
// proposal-values.integration.test.ts promises 2, 3 and 6 on random edits, and the rebase*.test.ts files hold more
// examples.
import { describe, expect, it } from "vitest";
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
  type FlowLayout,
  type GroupElement,
  groupElements,
  insertText,
  locateElement,
  mergeTableCells,
  moveBy,
  type Operation,
  type Proposal,
  resizeTableAxis,
  type ShapeElement,
  setPageNumbering,
  ungroupElements,
} from "./index.ts";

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
      textBox("Hello world"),
      createGroup("g", [shape("g1"), shape("g2")]),
      createTable("tbl", createFrame(0, 4000, 4000, 2000), 2, 2),
    ]),
    createSlide("s2"),
  );
  return deck;
}

const textBox = (content: string) => createTextBox("t", createFrame(0, 2000, 5000, 1000), createTextBody(paragraphs(content)));

/** sampleDeck with a in a flow layout of its slide. */
function arranged(): Deck {
  const deck = sampleDeck();
  deck.slides[0]!.layout = { type: "rows", gap: 0, padding: 0, children: [{ type: "element", elementId: "a" }] };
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

describe("1. A proposal is accepted whole or not at all", () => {
  it("leaves the document and its version unchanged when one operation conflicts", () => {
    const editor = new Editor(sampleDeck());
    const proposal = stale(editor, [rename("a", "Proposed"), ...moveBy(editor.deck, ["b"], 10, 0)], moveBy(editor.deck, ["b"], 0, 10));
    const before = editor.deck;
    const version = editor.version;
    expect(codes(proposal)).toEqual(["concurrent-edit"]);
    expect(editor.accept(proposal).ok).toBe(false);
    expect(editor.deck).toBe(before);
    expect(editor.version).toBe(version);
  });

  it("commits an accepted proposal as one history entry that undo restores", () => {
    const editor = new Editor(sampleDeck());
    const proposal = stale(editor, [rename("a", "Proposed"), rename("b", "Proposed")], insertText(editor.deck, "t", 0, ">> "));
    const before = editor.deck;
    expect(editor.accept(proposal).ok).toBe(true);
    expect(editor.undo()?.ok).toBe(true);
    expect(editor.deck).toStrictEqual(before);
  });
});

describe("2. Accepting never changes a target that was changed concurrently", () => {
  it.each<[string, (deck: Deck) => Operation[], (deck: Deck) => Operation[]]>([
    ["the same property", (d) => moveBy(d, ["a"], 10, 0), (d) => moveBy(d, ["a"], 0, 10)],
    ["an element that the proposal deletes", () => [{ type: "deleteElement", elementId: "a" }], () => [rename("a", "Edited")]],
    // Deleting a group or a slide deletes everything in it, including what was added to it concurrently.
    ["a child of a group that the proposal deletes", () => [{ type: "deleteElement", elementId: "g" }], () => [rename("g1", "Edited")]],
    // Grouping moves an element into a group by deleting and inserting it.
    [
      "the place of an element that the proposal moves, by grouping it",
      () => [{ type: "moveElement", elementId: "a", slideId: "s", parentId: null, index: 2 }],
      (d) => groupElements(d, ["a", "b"], "new"),
    ],
    // A copy of a slide holds a copy of each element on it.
    [
      "the place of an element that the proposal puts back with a copy of its slide",
      (d) => [
        { type: "deleteSlide", slideId: "s" },
        { type: "insertSlide", index: 0, slide: d.slides[0]! },
      ],
      () => [{ type: "moveElement", elementId: "a", slideId: "s2", parentId: null, index: 0 }],
    ],
    [
      "a slide that the proposal deletes, by adding an element to it",
      () => [{ type: "deleteSlide", slideId: "s2" }],
      () => [{ type: "insertElement", slideId: "s2", parentId: null, index: 0, element: shape("new") }],
    ],
    // A child list or a whole text is one value that holds every child or every paragraph.
    [
      "a child of a group whose child list the proposal replaces",
      (d) => [{ type: "setElementProps", elementId: "g", props: { children: (locateElement(d, "g")!.element as GroupElement).children } }],
      () => [rename("g1", "Edited")],
    ],
    [
      "the text box of a shape whose whole text the proposal replaces",
      (d) => [{ type: "setElementProps", elementId: "t", props: { text: (locateElement(d, "t")!.element as ShapeElement).text! } }],
      () => [{ type: "setTextBodyProps", elementId: "t", props: { anchor: "bottom" } }],
    ],
  ])("conflicts on %s", (_, proposal, concurrent) => {
    const editor = new Editor(sampleDeck());
    expect(codes(stale(editor, proposal(editor.deck), concurrent(editor.deck)))).toEqual(["concurrent-edit"]);
  });

  it("conflicts when an edit would remove an element from a flow layout changed concurrently", () => {
    const editor = new Editor(sampleDeck());
    const layout: FlowLayout = { type: "rows", gap: 0, padding: 0, children: [{ type: "element", elementId: "a" }] };
    const proposal = stale(editor, moveBy(editor.deck, ["a"], 10, 0), [{ type: "setSlideProps", slideId: "s", props: { layout } }]);
    expect(codes(proposal)).toEqual(["concurrent-edit"]);
  });

  // An earlier operation can make the two versions agree on a target halfway through the proposal. A later one that
  // overwrites or deletes the target still changes what a person changed.
  const moveTo = (slideId: string, index = 0): Operation => ({ type: "moveElement", elementId: "a", slideId, parentId: null, index });
  const resize = (axis: "row" | "column", size: number) => (d: Deck) => resizeTableAxis(d, "tbl", axis, 0, size);
  it.each<[string, (deck: Deck) => Operation[], (deck: Deck) => Operation[]]>([
    [
      "deletes an element after moving it where it was",
      () => [moveTo("s"), { type: "deleteElement", elementId: "a" }],
      () => [moveTo("s2")],
    ],
    [
      "deletes an element after moving it where a person did",
      () => [moveTo("s2"), { type: "deleteElement", elementId: "a" }],
      () => [moveTo("s2")],
    ],
    [
      "deletes a slide after moving into it an element that a person moved there",
      () => [moveTo("s2"), { type: "deleteSlide", slideId: "s2" }],
      () => [moveTo("s2")],
    ],
    [
      "sets a row height after setting the one a person set",
      (d) => [...resize("row", 3500)(d), ...resize("row", 4200)(d)],
      resize("row", 3500),
    ],
    [
      "deletes a table after setting the row height a person set",
      (d) => [...resize("row", 3500)(d), { type: "deleteElement", elementId: "tbl" }],
      resize("row", 3500),
    ],
    [
      "replaces an asset after making an element use it, as a person did",
      () => [
        { type: "setElementProps", elementId: "b", props: { fill: imageFill } },
        { type: "deleteAsset", assetId: "img" },
        {
          type: "insertAsset",
          index: 0,
          asset: { id: "img", kind: "image", mimeType: "image/png", uri: "memory:other", pixelWidth: 10, pixelHeight: 10 },
        },
      ],
      () => [{ type: "setElementProps", elementId: "b", props: { fill: imageFill } }],
    ],
    [
      "sets a column width after setting the one a person set",
      (d) => [...resize("column", 3500)(d), ...resize("column", 4200)(d)],
      resize("column", 3500),
    ],
  ])("conflicts when a proposal %s", (_, proposal, concurrent) => {
    const editor = new Editor(sampleDeck());
    expect(codes(stale(editor, proposal(editor.deck), concurrent(editor.deck)))).toEqual(["concurrent-edit"]);
  });

  it.each<[string, (deck: Deck) => Operation[], (deck: Deck) => Operation[]]>([
    ["moves an element where a person did", () => [moveTo("s2")], () => [moveTo("s2")]],
    ["sets the row height a person set", resize("row", 3500), resize("row", 3500)],
    // Deleting a group deletes what is still in it.
    [
      "deletes a group that a person moved a child out of",
      () => [{ type: "deleteElement", elementId: "g" }],
      () => [{ type: "moveElement", elementId: "g1", slideId: "s", parentId: null, index: 0 }],
    ],
  ])("merges a proposal that %s", (_, proposal, concurrent) => {
    const editor = new Editor(sampleDeck());
    const pending = stale(editor, proposal(editor.deck), concurrent(editor.deck));
    expect(pending.conflicts).toEqual([]);
    expect(editor.accept(pending).ok).toBe(true);
  });

  // The resize removes the layout at the proposal's version, so both versions lack it when the proposal sets it again.
  it("conflicts when a later operation would put back a layout that a person removed", () => {
    const editor = new Editor(arranged());
    const layout = editor.deck.slides[0]!.layout!;
    const resize = moveBy(editor.deck, ["a"], 10, 0);
    const proposal = stale(
      editor,
      [...resize, { type: "setSlideProps", slideId: "s", props: { layout } }],
      [{ type: "setSlideProps", slideId: "s", props: { layout: null } }],
    );
    expect(codes(proposal)).toEqual(["concurrent-edit"]);
  });
});

describe("3. The accepted document has the proposal's effect, with the values it wrote", () => {
  it("keeps both sides when they change different properties of an element", () => {
    const editor = new Editor(sampleDeck());
    const fill: Fill = { kind: "solid", color: { kind: "rgb", value: "FF0000" } };
    const proposal = stale(editor, [{ type: "setElementProps", elementId: "a", props: { fill } }], moveBy(editor.deck, ["a"], 0, 10));
    expect(editor.accept(proposal).ok).toBe(true);
    const a = locateElement(editor.deck, "a")!.element as ShapeElement;
    expect(a.fill).toEqual(fill);
    expect(a.frame.y).toBe(10);
  });

  // At the latest version the frame already has the proposed value, so the edit would no longer remove the layout.
  it("conflicts when a person made the same edit but kept the layout that the proposal removes", () => {
    const editor = new Editor(arranged());
    const [move] = moveBy(editor.deck, ["a"], 10, 0) as [Extract<Operation, { type: "setElementProps" }>];
    expect(codes(stale(editor, [move], [{ ...move, preserveLayout: true }]))).toEqual(["concurrent-edit"]);
  });
});

describe("4. A proposal merges unless a conflict rule applies", () => {
  it("merges text edits at different places in the same text", () => {
    const editor = new Editor(sampleDeck());
    const proposal = stale(
      editor,
      [...deleteText(editor.deck, "t", 6, 11), ...insertText(editor.deck, "t", 6, "there")],
      insertText(editor.deck, "t", 0, ">> "),
    );
    expect(editor.accept(proposal).ok).toBe(true);
    expect(text(editor)).toBe(">> Hello there");
  });

  it("merges formatting of the same characters with different style properties", () => {
    const editor = new Editor(sampleDeck());
    const proposal = stale(
      editor,
      [{ type: "formatText", elementId: "t", from: 0, to: 5, style: { italic: true } }],
      [{ type: "formatText", elementId: "t", from: 0, to: 5, style: { bold: true } }],
    );
    expect(editor.accept(proposal).ok).toBe(true);
  });

  it("merges after a concurrent change was undone", () => {
    const editor = new Editor(sampleDeck());
    const baseVersion = editor.version;
    const operations = moveBy(editor.deck, ["a"], 10, 0);
    expect(editor.transact({ operations: moveBy(editor.deck, ["a"], 0, 10) }).ok).toBe(true);
    expect(editor.undo()?.ok).toBe(true);
    expect(editor.accept(editor.propose({ baseVersion, operations })).ok).toBe(true);
  });

  it("merges an edit that writes the value the target already has", () => {
    const editor = new Editor(sampleDeck());
    expect(editor.accept(stale(editor, [rename("a", "Same")], [rename("a", "Same")])).ok).toBe(true);
  });

  // Undo restores the values, so the undone change is not concurrent even after other edits.
  it.each<[string, Operation[], (deck: Deck) => Operation[]]>([
    ["an element", [rename("a", "Proposed")], () => [{ type: "deleteElement", elementId: "a" }]],
    ["an element whose text the proposal edits", deleteText(sampleDeck(), "t", 0, 5), () => [{ type: "deleteElement", elementId: "t" }]],
    ["text", [{ type: "formatText", elementId: "t", from: 0, to: 5, style: { bold: true } }], (d) => deleteText(d, "t", 0, 5)],
    [
      "the use of an asset",
      [{ type: "deleteAsset", assetId: "img" }],
      () => [{ type: "setElementProps", elementId: "a", props: { fill: imageFill } }],
    ],
  ])("merges after a concurrent change to %s was undone and something else changed", (_, operations, undone) => {
    const editor = new Editor(sampleDeck());
    const baseVersion = editor.version;
    expect(editor.transact({ operations: undone(editor.deck) }).ok).toBe(true);
    expect(editor.undo()?.ok).toBe(true);
    expect(editor.transact({ operations: [rename("b", "Edited")] }).ok).toBe(true);
    expect(editor.accept(editor.propose({ baseVersion, operations })).ok).toBe(true);
  });

  // An edit and its undo cancel out, so the range they touched was not changed concurrently.
  it.each<[string, (deck: Deck) => Operation[], string]>([
    ["text was added elsewhere", (d) => insertText(d, "t", 11, "!"), " world!"],
    ["the text box changed", () => [{ type: "setTextBodyProps", elementId: "t", props: { anchor: "bottom" } }], " world"],
  ])("merges a text edit after a concurrent edit of the same range was undone and %s", (_, other, expected) => {
    const editor = new Editor(sampleDeck());
    const baseVersion = editor.version;
    const operations = deleteText(editor.deck, "t", 0, 5);
    expect(editor.transact({ operations: deleteText(editor.deck, "t", 0, 5) }).ok).toBe(true);
    expect(editor.undo()?.ok).toBe(true);
    expect(editor.transact({ operations: other(editor.deck) }).ok).toBe(true);
    expect(editor.accept(editor.propose({ baseVersion, operations })).ok).toBe(true);
    expect(text(editor)).toBe(expected);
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
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.errors.map((e) => e.code)).toEqual(["concurrent-edit"]);
  });
});

describe("Conflict rules", () => {
  it.each<[string, (deck: Deck) => Operation[], (deck: Deck) => Operation[], string]>([
    [
      "refers to an element that was deleted",
      (d) => moveBy(d, ["a"], 10, 0),
      () => [{ type: "deleteElement", elementId: "a" }],
      "target-deleted",
    ],
    // An element deleted and inserted again with the same ID is compared by value. Its text changed without edits that
    // say where, so the proposal's offsets cannot address it.
    [
      "edits the text of an element that was replaced with other text",
      (d) => deleteText(d, "t", 0, 5),
      () => [
        { type: "deleteElement", elementId: "t" },
        { type: "insertElement", slideId: "s", parentId: null, index: 2, element: textBox("Human world") },
      ],
      "concurrent-edit",
    ],
    [
      "edits the text of an element whose slide was replaced",
      (d) => deleteText(d, "t", 0, 5),
      (d) => [
        { type: "deleteSlide", slideId: "s" },
        {
          type: "insertSlide",
          index: 0,
          slide: { ...d.slides[0]!, elements: d.slides[0]!.elements.map((el) => (el.id === "t" ? textBox("Human world") : el)) },
        },
      ],
      "concurrent-edit",
    ],
    // Putting an element back would undo its deletion.
    [
      "puts back an element that was deleted, by ungrouping",
      (d) => ungroupElements(d, ["g"]),
      () => [{ type: "deleteElement", elementId: "g2" }],
      "target-deleted",
    ],
    [
      "puts back an element that was deleted, by inserting a copy of its slide",
      (d) => [
        { type: "deleteSlide", slideId: "s" },
        { type: "insertSlide", index: 0, slide: d.slides[0]! },
      ],
      () => [{ type: "deleteElement", elementId: "a" }],
      "target-deleted",
    ],
    [
      "uses an asset that was deleted",
      () => [{ type: "setElementProps", elementId: "a", props: { fill: imageFill } }],
      () => [{ type: "deleteAsset", assetId: "img" }],
      "target-deleted",
    ],
    // The proposal chose the image that the asset held.
    [
      "uses an asset whose image was replaced",
      () => [{ type: "setElementProps", elementId: "a", props: { fill: imageFill } }],
      (d) => [
        { type: "deleteAsset", assetId: "img" },
        { type: "insertAsset", index: 0, asset: { ...d.assets[0]!, uri: "memory:other" } },
      ],
      "concurrent-edit",
    ],
    [
      "deletes an asset that a concurrent change started to use",
      () => [{ type: "deleteAsset", assetId: "img" }],
      () => [{ type: "setElementProps", elementId: "a", props: { fill: imageFill } }],
      "concurrent-edit",
    ],
    // The merged document must be valid. A group needs a child, so removals that together empty it conflict.
    [
      "removes the last child of a group whose other children were removed concurrently",
      () => [{ type: "deleteElement", elementId: "g2" }],
      () => [{ type: "deleteElement", elementId: "g1" }],
      "concurrent-edit",
    ],
    ["replaces text that was replaced", (d) => deleteText(d, "t", 0, 5), (d) => insertText(d, "t", 2, "X"), "text-overlap"],
    [
      "replaces text that was formatted",
      (d) => deleteText(d, "t", 0, 5),
      () => [{ type: "formatText", elementId: "t", from: 2, to: 4, style: { bold: true } }],
      "text-overlap",
    ],
    [
      "formats characters with a style property that was set on them",
      () => [{ type: "formatText", elementId: "t", from: 0, to: 5, style: { color: { kind: "rgb", value: "0000FF" } } }],
      () => [{ type: "formatText", elementId: "t", from: 3, to: 8, style: { color: { kind: "rgb", value: "FF0000" } } }],
      "concurrent-edit",
    ],
  ])("conflicts when a proposal %s", (_, proposal, concurrent, code) => {
    const editor = new Editor(sampleDeck());
    expect(codes(stale(editor, proposal(editor.deck), concurrent(editor.deck)))).toEqual([code]);
  });
});

// These rules conflict even when no target is changed on both sides. Most of these operations name their target
// through a list or a position that a concurrent change can reshape, so applying them could write to the wrong place.
describe("Conservative conflict rules", () => {
  it.each<[string, (deck: Deck) => Operation[], (deck: Deck) => Operation[]]>([
    // The cell list changes shape, so any edit to the table could land on the wrong cell.
    [
      "merging table cells and renaming the table",
      (d) => mergeTableCells(d, "tbl", { row: 0, column: 0, rowSpan: 1, columnSpan: 2 }),
      () => [rename("tbl", "Edited")],
    ],
    // Cells, rows and columns are positional.
    [
      "inserting a table row and deleting another row",
      () => [
        { type: "insertTableAxis", elementId: "tbl", axis: "row", axisId: "new", beforeId: "tbl.row0", cellIds: ["n0", "n1"], size: 1000 },
      ],
      () => [{ type: "deleteTableAxis", elementId: "tbl", axis: "row", axisId: "tbl.row1" }],
    ],
    [
      "inserting a table row and editing the text of a cell",
      () => [{ type: "insertTableAxis", elementId: "tbl", axis: "row", axisId: "new", beforeId: null, cellIds: ["n0", "n1"], size: 1000 }],
      () => [{ type: "replaceText", elementId: "tbl", cellId: "tbl.r0c0", from: 0, to: 0, paragraphs: paragraphs("x") }],
    ],
    [
      "resizing a table row and moving the table",
      () => [{ type: "setTableAxisSize", elementId: "tbl", axis: "row", axisId: "tbl.row0", size: 1500 }],
      (d) => moveBy(d, ["tbl"], 10, 0),
    ],
    // A concurrent replacement can shift which paragraph the index names.
    [
      "setting a paragraph property by its index and replacing text in the same text",
      () => [{ type: "setParagraphProps", elementId: "t", index: 0, props: { align: "center" } }],
      (d) => insertText(d, "t", 0, "X"),
    ],
    // The metadata names an entry in the table structure.
    [
      "setting the metadata of a table row and inserting a row",
      () => [{ type: "setMetadata", target: { kind: "tableRow", elementId: "tbl", rowId: "tbl.row0" }, metadata: { note: "x" } }],
      () => [{ type: "insertTableAxis", elementId: "tbl", axis: "row", axisId: "new", beforeId: null, cellIds: ["n0", "n1"], size: 1000 }],
    ],
    // The operation names the slide that the group was on.
    [
      "putting an element into a group and moving the group to another slide",
      () => [{ type: "insertElement", slideId: "s", parentId: "g", index: 0, element: shape("new") }],
      () => [{ type: "moveElement", elementId: "g", slideId: "s2", parentId: null, index: 0 }],
    ],
  ])("conflicts on %s", (_, proposal, concurrent) => {
    const editor = new Editor(sampleDeck());
    expect(codes(stale(editor, proposal(editor.deck), concurrent(editor.deck)))).toEqual(["concurrent-edit"]);
  });
});

describe("Rebasing changes where an operation applies, never the values it writes", () => {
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

  it("keeps a move before the sibling that followed it at the base version", () => {
    const editor = new Editor(sampleDeck());
    const move: Operation = { type: "moveElement", elementId: "a", slideId: "s", parentId: null, index: 2 };
    expect(editor.accept(stale(editor, [move], [insert("u", 0)])).ok).toBe(true);
    expect(ids(editor).slice(0, 5)).toEqual(["u", "b", "t", "a", "g"]);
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

  it("shifts text offsets by concurrent replacements before them, putting a concurrent insertion at the same offset first", () => {
    const editor = new Editor(sampleDeck());
    const proposal = stale(
      editor,
      [...insertText(editor.deck, "t", 11, "!"), ...insertText(editor.deck, "t", 0, "P")],
      insertText(editor.deck, "t", 0, "C"),
    );
    expect(editor.accept(proposal).ok).toBe(true);
    expect(text(editor)).toBe("CPHello world!");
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

// An error means that the proposal or the editor's log cannot be read, not that both sides changed the same thing:
// an invalid operation, a base version older than the log, an operation that cannot be applied, or a log that is not
// the history of the document (see rebase-effects.integration.test.ts).
describe("Errors are not conflicts", () => {
  it("reports an invalid operation before rebasing", () => {
    const editor = new Editor(sampleDeck());
    const proposal = stale(
      editor,
      [{ type: "setElementProps", elementId: "a", props: { frame: "wide" } } as unknown as Operation],
      [rename("a", "Edited")],
    );
    expect(proposal.conflicts).toEqual([]);
    expect(proposal.errors.length).toBeGreaterThan(0);
  });

  it.each<[string, (deck: Deck) => Operation[]]>([
    ["another element changed", () => [rename("b", "Edited")]],
    ["its text changed", (d) => insertText(d, "t", 2, "z")],
    ["its target was deleted", () => [{ type: "deleteElement", elementId: "t" }]],
  ])("reports an operation that cannot be applied at the proposal's version, also after %s", (_, concurrent) => {
    const editor = new Editor(sampleDeck());
    const operations: Operation[] = [{ type: "replaceText", elementId: "t", from: 0, to: 99, paragraphs: paragraphs("x") }];
    const proposal = stale(editor, operations, concurrent(editor.deck));
    expect(proposal.conflicts).toEqual([]);
    expect(proposal.errors.map((e) => [e.code, e.path])).toEqual([["invalid-range", ["operations", 0]]]);
  });

  it("reports an invalid operation after an operation that conflicts", () => {
    const editor = new Editor(sampleDeck());
    const operations: Operation[] = [
      rename("a", "Proposed"),
      { type: "replaceText", elementId: "t", from: 0, to: 99, paragraphs: paragraphs("x") },
    ];
    const proposal = stale(editor, operations, [{ type: "deleteElement", elementId: "a" }]);
    expect(proposal.conflicts).toEqual([]);
    expect(proposal.errors.map((e) => [e.code, e.path])).toEqual([["invalid-range", ["operations", 1]]]);
  });

  // The author could not have meant an element created after the proposal's version.
  it("reports an operation on an element that the proposal's version lacks, even when one with that ID was added", () => {
    const editor = new Editor(sampleDeck());
    const added: Operation = { type: "insertElement", slideId: "s", parentId: null, index: 0, element: shape("new") };
    const proposal = stale(editor, [{ type: "deleteElement", elementId: "new" }], [added]);
    expect(proposal.conflicts).toEqual([]);
    expect(proposal.errors.map((e) => e.code)).toEqual(["not-found"]);
  });

  it("reports a base version older than the editor's log", () => {
    const editor = new Editor(sampleDeck(), { logLimit: 2 });
    for (let i = 0; i < 4; i++) expect(editor.transact({ operations: moveBy(editor.deck, ["a"], 1, 0) }).ok).toBe(true);
    expect(editor.propose({ baseVersion: 0, operations: [] }).errors.map((e) => e.code)).toEqual(["base-too-old"]);
  });
});

// Changed concurrently compares values, so different operations that end in the same document rebase a proposal alike.
describe("6. Only the values of the document decide", () => {
  const moveA = (index: number): Operation => ({ type: "moveElement", elementId: "a", slideId: "s", parentId: null, index });
  const regroup = (editor: Editor) => {
    expect(editor.transact({ operations: groupElements(editor.deck, ["a", "t"], "new") }).ok).toBe(true);
    expect(editor.transact({ operations: ungroupElements(editor.deck, ["new"]) }).ok).toBe(true);
  };
  const run = (operations: (deck: Deck) => Operation[]) => (editor: Editor) =>
    expect(editor.transact({ operations: operations(editor.deck) }).ok).toBe(true);
  const renamed = (editor: Editor) => run(() => [rename("t", "Renamed")])(editor);
  it.each<[string, ((editor: Editor) => void)[], (deck: Deck) => Operation[], boolean]>([
    // Grouping a with t and ungrouping them leaves a after b, as moving it there does.
    ["moves an element to the end", [regroup, run(() => [moveA(1)])], () => [moveA(4)], true],
    // Deleting an element changes its order with every sibling, and a may have moved.
    ["deletes an element", [regroup, run(() => [moveA(1)])], () => [{ type: "deleteElement", elementId: "a" }], false],
    [
      "edits the text of an element",
      [
        renamed,
        run((d) => [
          { type: "deleteElement", elementId: "t" },
          {
            type: "insertElement",
            slideId: "s",
            parentId: null,
            index: 2,
            element: { ...locateElement(d, "t")!.element, name: "Renamed" },
          },
        ]),
        (editor) => {
          run(() => [{ type: "deleteElement", elementId: "t" }])(editor);
          expect(editor.undo()?.ok).toBe(true);
          renamed(editor);
        },
      ],
      (d) => deleteText(d, "t", 0, 5),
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

// Every pair of a pending deletion and a concurrent insertion of "!" in "Hello world", with and without an undone
// deletion of the same range before the insertion.
describe("6. Only the values of the document decide, for every text range", () => {
  // 792 pairs, each through two editors, take most of a second.
  it("judges an insertion alike after a deletion of the pending range was undone", { timeout: 10_000 }, () => {
    const length = "Hello world".length;
    const deck = createEmptyDeck();
    deck.slides.push(createSlide("s", [textBox("Hello world")]));
    const outcome = (from: number, to: number, at: number, undone: boolean) => {
      const editor = new Editor(deck);
      const operations = deleteText(editor.deck, "t", from, to);
      if (undone) {
        expect(editor.transact({ operations }).ok).toBe(true);
        expect(editor.undo()?.ok).toBe(true);
      }
      expect(editor.transact({ operations: insertText(editor.deck, "t", at, "!") }).ok).toBe(true);
      const { preview, conflicts } = editor.propose({ baseVersion: 0, operations });
      return conflicts.length ? "conflict" : JSON.stringify((locateElement(preview!, "t")!.element as ShapeElement).text);
    };
    const differ: string[] = [];
    for (let from = 0; from < length; from++)
      for (let to = from + 1; to <= length; to++)
        for (let at = 0; at <= length; at++)
          if (outcome(from, to, at, false) !== outcome(from, to, at, true)) differ.push(`[${from}, ${to}) at ${at}`);
    expect(differ).toEqual([]);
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
