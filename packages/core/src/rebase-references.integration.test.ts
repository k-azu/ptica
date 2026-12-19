// A stale proposal that would refer to something a concurrent edit took away, or take away something a concurrent edit
// started to use, is returned as a conflict instead of failing when it is applied.

import {
  addConnector,
  addStandardMaster,
  applyMasterLayout,
  type Conflict,
  type CustomElement,
  createEmptyDeck,
  createFrame,
  createGroup,
  createImage,
  createMasterLayout,
  createShape,
  createSlide,
  createTable,
  type Deck,
  deleteMasterLayout,
  deleteSlideMaster,
  Editor,
  type Fill,
  type Operation,
  setDefaultMasterLayout,
  upsertMasterLayout,
  upsertSlideMaster,
} from "@ptica/core/app-api";
import { describe, expect, it } from "vitest";

const shape = (id: string) => createShape(id, "rect", createFrame(0, 0, 1000, 1000));
const imageFill: Fill = { kind: "image", assetId: "img", crop: { left: 0, top: 0, right: 0, bottom: 0 } };

function withAsset(): Deck {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "img", kind: "image", mimeType: "image/png", uri: "memory:img", pixelWidth: 10, pixelHeight: 10 });
  deck.slides.push(createSlide("s", [shape("a")]));
  return deck;
}

function propose(editor: Editor, operations: Operation[]) {
  const proposal = editor.propose({ baseVersion: 0, operations });
  return { codes: proposal.conflicts.map((c) => c.code), errors: proposal.errors, proposal };
}

function commit(editor: Editor, operations: Operation[]) {
  expect(editor.transact({ operations }).ok).toBe(true);
}

describe("assets", () => {
  it.each<[string, Operation]>([
    [
      "an image",
      { type: "insertElement", slideId: "s", parentId: null, index: 1, element: createImage("i", "img", createFrame(0, 0, 100, 100)) },
    ],
    ["a shape fill", { type: "setElementProps", elementId: "a", props: { fill: imageFill } }],
    ["a slide background", { type: "setSlideProps", slideId: "s", props: { background: imageFill } }],
  ])("conflicts when a proposal deletes an asset that a human started to use in %s", (_, use) => {
    const editor = new Editor(withAsset());
    commit(editor, [use]);
    const { codes, errors } = propose(editor, [{ type: "deleteAsset", assetId: "img" }]);
    expect(errors).toEqual([]);
    expect(codes).toEqual(["concurrent-edit"]);
  });

  it.each<[string, Operation]>([
    ["a shape fill", { type: "setElementProps", elementId: "a", props: { fill: imageFill } }],
    ["a slide background", { type: "setSlideProps", slideId: "s", props: { background: imageFill } }],
    ["a new slide", { type: "insertSlide", index: 1, slide: { ...createSlide("t"), background: imageFill } }],
  ])("conflicts when a proposal uses an asset in %s that a human deleted", (_, use) => {
    const editor = new Editor(withAsset());
    commit(editor, [{ type: "deleteAsset", assetId: "img" }]);
    const { codes, errors } = propose(editor, [use]);
    expect(errors).toEqual([]);
    expect(codes).toEqual(["target-deleted"]);
  });

  it("deletes an asset that a human did not start to use", () => {
    const editor = new Editor(withAsset());
    commit(editor, [{ type: "setElementProps", elementId: "a", props: { name: "Box" } }]);
    const { proposal } = propose(editor, [{ type: "deleteAsset", assetId: "img" }]);
    expect(proposal.conflicts).toEqual([]);
    expect(editor.accept(proposal).ok).toBe(true);
    expect(editor.deck.assets).toEqual([]);
  });
});

describe("groups", () => {
  function setup() {
    const deck = createEmptyDeck();
    deck.slides.push(
      createSlide("s1", [createGroup("g", [shape("a"), createGroup("h", [shape("b"), shape("c")])]), shape("x"), shape("y")]),
    );
    deck.slides.push(createSlide("s2"));
    return new Editor(deck);
  }
  const into = (parentId: string): Operation[][] => [
    [{ type: "insertElement", slideId: "s1", parentId, index: 0, element: shape("new") }],
    [{ type: "moveElement", elementId: "x", slideId: "s1", parentId, index: 0 }],
  ];

  it.each(["g", "h"])("conflicts when a proposal puts an element into group %s after a human moved g to another slide", (parentId) => {
    for (const operations of into(parentId)) {
      const editor = setup();
      commit(editor, [{ type: "moveElement", elementId: "g", slideId: "s2", parentId: null, index: 0 }]);
      const { codes, errors, proposal } = propose(editor, operations);
      expect(proposal.conflicts.map((c) => c.target)).toEqual([`element:${parentId}`]);
      expect(errors).toEqual([]);
      expect(codes).toEqual(["concurrent-edit"]);
    }
  });

  it("puts an element into a group that a human moved to the front on the same slide", () => {
    for (const operations of into("h")) {
      const editor = setup();
      commit(editor, [{ type: "moveElement", elementId: "g", slideId: "s1", parentId: null, index: 2 }]);
      const { proposal } = propose(editor, operations);
      expect(proposal.conflicts).toEqual([]);
      expect(editor.accept(proposal).ok).toBe(true);
    }
  });
});

describe("connectors and image attachments", () => {
  function twoShapes() {
    const deck = createEmptyDeck();
    deck.slides.push(
      createSlide("s", [
        createShape("a", "rect", createFrame(0, 0, 1000, 1000)),
        createShape("b", "rect", createFrame(4000, 0, 1000, 1000)),
      ]),
    );
    return new Editor(deck);
  }

  it("conflicts with target-deleted when a proposal connects a line to a shape a human deleted", () => {
    const editor = twoShapes();
    const connectOps = addConnector(editor.deck, "conn", "a", "b");
    commit(editor, [{ type: "deleteElement", elementId: "a" }]);
    const { codes, errors, proposal } = propose(editor, connectOps);
    expect(errors).toEqual([]);
    expect(codes).toEqual(["target-deleted"]);
    expect(proposal.conflicts[0]!.target).toBe("element:a");
  });

  it("conflicts with concurrent-edit when a stale proposal deletes a shape a human connected a line to", () => {
    const editor = twoShapes();
    commit(editor, addConnector(editor.deck, "conn", "a", "b"));
    const { codes, errors, proposal } = propose(editor, [{ type: "deleteElement", elementId: "a" }]);
    expect(errors).toEqual([]);
    expect(codes).toEqual(["concurrent-edit"]);
    expect(proposal.conflicts[0]!.target).toBe("element:a");
  });

  function imageAndShape() {
    const deck = createEmptyDeck();
    deck.assets.push({ id: "img", kind: "image", mimeType: "image/png", uri: "memory:img", pixelWidth: 10, pixelHeight: 10 });
    deck.slides.push(
      createSlide("s", [
        createImage("photo", "img", createFrame(0, 0, 4000, 4000)),
        createShape("callout", "rect", createFrame(1000, 1000, 1000, 1000)),
      ]),
    );
    return new Editor(deck);
  }

  const attachCallout: Operation = {
    type: "setElementProps",
    elementId: "callout",
    props: { attachedTo: { elementId: "photo", region: { x: 25000, y: 25000, width: 25000, height: 25000 } } },
  };

  it("conflicts with target-deleted when a proposal attaches a shape to an image a human deleted", () => {
    const editor = imageAndShape();
    commit(editor, [{ type: "deleteElement", elementId: "photo" }]);
    const { codes, errors, proposal } = propose(editor, [attachCallout]);
    expect(errors).toEqual([]);
    expect(codes).toEqual(["target-deleted"]);
    expect(proposal.conflicts[0]!.target).toBe("element:photo");
  });

  it("conflicts with concurrent-edit when a stale proposal deletes an image a human attached a shape to", () => {
    const editor = imageAndShape();
    commit(editor, [attachCallout]);
    const { codes, errors, proposal } = propose(editor, [{ type: "deleteElement", elementId: "photo" }]);
    expect(errors).toEqual([]);
    expect(codes).toEqual(["concurrent-edit"]);
    expect(proposal.conflicts[0]!.target).toBe("element:photo");
  });
});

describe("custom element references", () => {
  const customReferencingA: CustomElement = {
    type: "custom",
    id: "widget",
    name: "Widget",
    role: "none",
    description: "",
    extension: "test.widget",
    dataVersion: 1,
    frame: createFrame(0, 0, 1000, 1000),
    data: {},
    references: { assets: {}, elements: { anchor: "a" } },
  };
  const insertWidget: Operation = { type: "insertElement", slideId: "s", parentId: null, index: 1, element: customReferencingA };

  it("conflicts with target-deleted when a proposal references an element a human deleted", () => {
    const editor = new Editor(withAsset());
    commit(editor, [{ type: "deleteElement", elementId: "a" }]);
    const { codes, errors, proposal } = propose(editor, [insertWidget]);
    expect(errors).toEqual([]);
    expect(codes).toEqual(["target-deleted"]);
    expect(proposal.conflicts[0]!.target).toBe("element:a");
  });

  it("conflicts with concurrent-edit when a stale proposal deletes an element a human referenced from a custom element", () => {
    const editor = new Editor(withAsset());
    commit(editor, [insertWidget]);
    const { codes, errors, proposal } = propose(editor, [{ type: "deleteElement", elementId: "a" }]);
    expect(errors).toEqual([]);
    expect(codes).toEqual(["concurrent-edit"]);
    expect(proposal.conflicts[0]!.target).toBe("element:a");
  });
});

describe("master layouts and master assets", () => {
  function withMasterLayouts() {
    const deck = withAsset();
    const editor = new Editor(deck);
    commit(editor, addStandardMaster(editor.deck, "m1"));
    return { editor, baseVersion: editor.version };
  }

  it("conflicts when a proposal assigns a layout that a human deleted", () => {
    const { editor, baseVersion } = withMasterLayouts();
    const layoutId = editor.deck.masterLayouts![1]!.id;
    const assignOps = applyMasterLayout(editor.deck, "s", layoutId);
    commit(editor, deleteMasterLayout(editor.deck, layoutId));
    const proposal = editor.propose({ baseVersion, operations: assignOps });
    expect(proposal.errors).toEqual([]);
    expect(proposal.conflicts.map((c) => [c.code, c.target])).toEqual([["target-deleted", "deck:masterLayouts"]]);
  });

  it("conflicts when a stale proposal deletes a layout that a human assigned to a slide", () => {
    const { editor, baseVersion } = withMasterLayouts();
    const layoutId = editor.deck.masterLayouts![1]!.id;
    const deleteOps = deleteMasterLayout(editor.deck, layoutId);
    commit(editor, applyMasterLayout(editor.deck, "s", layoutId));
    const proposal = editor.propose({ baseVersion, operations: deleteOps });
    expect(proposal.errors).toEqual([]);
    expect(proposal.conflicts.map((c) => [c.code, c.target])).toEqual([["concurrent-edit", "deck:masterLayouts"]]);
  });

  it("conflicts when a stale proposal deletes a layout that a human set as defaultMasterLayoutId", () => {
    const { editor, baseVersion } = withMasterLayouts();
    const layoutId = editor.deck.masterLayouts![1]!.id;
    const deleteOps = deleteMasterLayout(editor.deck, layoutId);
    commit(editor, setDefaultMasterLayout(editor.deck, layoutId));
    const proposal = editor.propose({ baseVersion, operations: deleteOps });
    expect(proposal.errors).toEqual([]);
    expect(proposal.conflicts.map((c) => [c.code, c.target])).toEqual([["concurrent-edit", "deck:masterLayouts"]]);
  });

  it("conflicts when a master layout starts using an asset that a stale proposal deletes", () => {
    const { editor, baseVersion } = withMasterLayouts();
    const layout = editor.deck.masterLayouts![1]!;
    commit(editor, upsertMasterLayout(editor.deck, { ...layout, background: imageFill }));
    const proposal = editor.propose({ baseVersion, operations: [{ type: "deleteAsset", assetId: "img" }] });
    expect(proposal.errors).toEqual([]);
    expect(proposal.conflicts.map((c) => [c.code, c.target])).toEqual([["concurrent-edit", "asset:img"]]);
  });

  it("conflicts when a proposal updates a master layout to use an asset that a human deleted", () => {
    const { editor, baseVersion } = withMasterLayouts();
    const layout = editor.deck.masterLayouts![1]!;
    const useOps = upsertMasterLayout(editor.deck, { ...layout, background: imageFill });
    commit(editor, [{ type: "deleteAsset", assetId: "img" }]);
    const proposal = editor.propose({ baseVersion, operations: useOps });
    expect(proposal.errors).toEqual([]);
    expect(proposal.conflicts.map((c) => [c.code, c.target])).toEqual([["target-deleted", "asset:img"]]);
  });
});

describe("the conflict a missing dependency reports", () => {
  /** Masters m1, with the standard layouts, and m2, with none. */
  function withTwoMasters() {
    const editor = new Editor(withAsset());
    commit(editor, addStandardMaster(editor.deck, "m1"));
    commit(editor, upsertSlideMaster(editor.deck, { ...editor.deck.masters![0]!, id: "m2", name: "Second", elements: [] }));
    return { editor, baseVersion: editor.version };
  }
  const layoutOfM2 = (deck: Deck) => createMasterLayout(deck, "m2", "m2.layout", "Layout");
  const useImage: Operation = { type: "setElementProps", elementId: "a", props: { fill: imageFill } };
  const deleteImage: Operation = { type: "deleteAsset", assetId: "img" };

  it.each<[string, (editor: Editor) => { human: Operation[]; proposal: Operation[] }, Conflict]>([
    [
      "a proposal uses an asset that a human deleted",
      () => ({ human: [deleteImage], proposal: [useImage] }),
      { index: 1, code: "target-deleted", target: "asset:img", message: "Asset img was deleted concurrently." },
    ],
    [
      "a proposal assigns a layout that a human deleted",
      ({ deck }) => {
        const layoutId = deck.masterLayouts![1]!.id;
        return { human: deleteMasterLayout(deck, layoutId), proposal: applyMasterLayout(deck, "s", layoutId) };
      },
      { index: 1, code: "target-deleted", target: "deck:masterLayouts", message: "Master layout m1.layout2 was deleted concurrently." },
    ],
    [
      "a proposal adds a layout to a master that a human deleted",
      ({ deck }) => ({ human: deleteSlideMaster(deck, "m2"), proposal: layoutOfM2(deck) }),
      { index: 1, code: "target-deleted", target: "deck:masters", message: "Slide master m2 was deleted concurrently." },
    ],
    [
      "a stale proposal deletes an asset that a human started to use",
      () => ({ human: [useImage], proposal: [deleteImage] }),
      { index: 1, code: "concurrent-edit", target: "asset:img", message: "Element a (Shape a) now depends on asset img." },
    ],
    [
      "a stale proposal deletes a layout that a human assigned",
      ({ deck }) => {
        const layoutId = deck.masterLayouts![1]!.id;
        return { human: applyMasterLayout(deck, "s", layoutId), proposal: deleteMasterLayout(deck, layoutId) };
      },
      { index: 1, code: "concurrent-edit", target: "deck:masterLayouts", message: "Slide s now depends on master layout m1.layout2." },
    ],
    [
      "a stale proposal deletes a master that a human added a layout to",
      ({ deck }) => ({ human: layoutOfM2(deck), proposal: deleteSlideMaster(deck, "m2") }),
      {
        index: 1,
        code: "concurrent-edit",
        target: "deck:masters",
        message: "The deck's masterLayouts now depends on slide master m2.",
      },
    ],
  ])("when %s", (_, edits, expected) => {
    const { editor, baseVersion } = withTwoMasters();
    const { human, proposal } = edits(editor);
    commit(editor, human);
    // An unrelated first operation shows that the conflict points at the operation that needs or deletes the target.
    const unrelated: Operation = { type: "insertSlide", index: 1, slide: createSlide("extra") };
    const result = editor.propose({ baseVersion, operations: [unrelated, ...proposal] });
    expect(result.errors).toEqual([]);
    expect(result.conflicts).toEqual([expected]);
  });
});

describe("cross-kind duplicate IDs", () => {
  it("reports a conflict instead of an apply error when concurrent edits introduce the same ID across different entity kinds", () => {
    const editor = new Editor(withAsset());
    commit(editor, [{ type: "insertSlide", index: 1, slide: createSlide("shared-id") }]);
    const { codes, errors } = propose(editor, [
      { type: "insertElement", slideId: "s", parentId: null, index: 1, element: shape("shared-id") },
    ]);
    expect(errors).toEqual([]);
    expect(codes).toEqual(["concurrent-edit"]);
  });

  it("reports a conflict when a table cell/row ID collides with a concurrently inserted element ID", () => {
    const editor = new Editor(withAsset());
    const table = createTable("tbl", createFrame(0, 0, 2000, 1000), 1, 1);
    const cellId = table.cells[0]!.id;
    commit(editor, [{ type: "insertElement", slideId: "s", parentId: null, index: 1, element: shape(cellId) }]);
    const { codes, errors } = propose(editor, [{ type: "insertElement", slideId: "s", parentId: null, index: 1, element: table }]);
    expect(errors).toEqual([]);
    expect(codes).toEqual(["concurrent-edit"]);
  });
});
