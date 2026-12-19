// Proposals that replace a whole list or change properties implicitly must not overwrite concurrent edits.

import {
  type Conflict,
  createEmptyDeck,
  createFrame,
  createGroup,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextRun,
  type Deck,
  Editor,
  type GroupElement,
  locateElement,
  type Operation,
  type SlideElement,
} from "@ptica/core/app-api";
import { describe, expect, it } from "vitest";

const frame = (x = 0) => createFrame(x, 0, 100000, 100000);

function deck(...elements: SlideElement[]): Deck {
  const d = createEmptyDeck();
  d.slides.push(createSlide("s", elements), createSlide("s2", []));
  return d;
}

function sample(): Editor {
  const inner = createGroup("h", [
    createShape("c", "rect", frame(400000), { text: createTextBody([createParagraph([createTextRun("Inner")])]) }),
  ]);
  return new Editor(
    deck(
      createGroup("g", [createShape("a", "rect", frame()), createShape("b", "rect", frame(200000)), inner]),
      createShape("x", "rect", frame(800000)),
    ),
  );
}

function group(editor: Editor, id = "g"): GroupElement {
  return locateElement(editor.deck, id)!.element as GroupElement;
}

/** A proposal made at version 0 that renames child a by replacing the whole child list. */
function staleChildren(editor: Editor): Operation[] {
  const children = structuredClone(group(editor).children);
  children[0] = { ...children[0]!, name: "AI" };
  return [{ type: "setElementProps", elementId: "g", props: { children } }];
}

function expectConflict(editor: Editor, operations: Operation[], code: Conflict["code"], target: string): void {
  const before = editor.deck;
  const proposal = editor.propose({ baseVersion: 0, operations });
  expect(proposal.conflicts.map((conflict) => [conflict.code, conflict.target])).toEqual([[code, target]]);
  expect(editor.accept(proposal)).toMatchObject({ ok: false, errors: [{ code }] });
  expect(editor.deck).toBe(before);
}

function commit(editor: Editor, operations: Operation[]): void {
  expect(editor.transact({ operations }).ok).toBe(true);
}

describe("replacing the child list of a group", () => {
  const humanEdits: [string, Operation[], Conflict["code"], string][] = [
    ["deletes a child", [{ type: "deleteElement", elementId: "b" }], "target-deleted", "element:b"],
    ["renames a child", [{ type: "setElementProps", elementId: "b", props: { name: "Human" } }], "concurrent-edit", "element:b"],
    [
      "edits the text of a nested child",
      [{ type: "replaceText", elementId: "c", from: 0, to: 5, paragraphs: [createParagraph([createTextRun("Edited")])] }],
      "concurrent-edit",
      "element:c",
    ],
    ["deletes a nested group", [{ type: "deleteElement", elementId: "h" }], "target-deleted", "element:h"],
    [
      "inserts a child",
      [{ type: "insertElement", slideId: "s", parentId: "g", index: 0, element: createShape("n", "rect", frame()) }],
      "concurrent-edit",
      "element:n",
    ],
    [
      "moves a child out of the group",
      [{ type: "moveElement", elementId: "b", slideId: "s2", parentId: null, index: 0 }],
      "concurrent-edit",
      "element:b",
    ],
  ];
  it.each(humanEdits)("conflicts with a stale proposal when a person %s", (_, operations, code, target) => {
    const editor = sample();
    const proposal = staleChildren(editor);
    commit(editor, operations);
    expectConflict(editor, proposal, code, target);
  });

  it("conflicts when a person replaced the child list and a stale proposal edits a child", () => {
    const editor = sample();
    const children = group(editor).children.filter((child) => child.id !== "a");
    commit(editor, [{ type: "setElementProps", elementId: "g", props: { children } }]);
    expectConflict(editor, [{ type: "setElementProps", elementId: "a", props: { name: "AI" } }], "target-deleted", "element:a");
  });

  // The group's own properties and its children are different elements.
  it("merges a replacement with a move of the group", () => {
    const editor = sample();
    const proposal = staleChildren(editor);
    commit(editor, [{ type: "setElementProps", elementId: "g", props: { frame: { ...group(editor).frame, x: 50000 } } }]);
    expect(editor.accept(editor.propose({ baseVersion: 0, operations: proposal })).ok).toBe(true);
    expect(group(editor).frame.x).toBe(50000);
    expect(locateElement(editor.deck, "a")!.element.name).toBe("AI");
  });

  it("still merges a replacement with an edit outside the group", () => {
    const editor = sample();
    const proposal = staleChildren(editor);
    commit(editor, [{ type: "setElementProps", elementId: "x", props: { name: "Human" } }]);
    const result = editor.accept(editor.propose({ baseVersion: 0, operations: proposal }));
    expect(result.ok).toBe(true);
    expect(locateElement(editor.deck, "x")!.element.name).toBe("Human");
    expect(locateElement(editor.deck, "a")!.element.name).toBe("AI");
  });
});

describe("properties a change implies", () => {
  const path = (x: number) => ({
    axis: "x" as const,
    width: 100000,
    height: 100000,
    points: [
      { x: 0, y: 0 },
      { x, y: 0 },
      { x, y: 100000 },
      { x: 100000, y: 100000 },
    ],
  });
  const connector = () => new Editor(deck(createShape("edge", "line", frame(), { routing: "elbow", connectorPath: path(50000) })));
  const set = (props: Extract<Operation, { type: "setElementProps" }>["props"]): Operation[] => [
    { type: "setElementProps", elementId: "edge", props },
  ];

  it("conflicts when a stale routing change would clear a newer manual bend", () => {
    const editor = connector();
    const proposal = set({ routing: "straight" });
    commit(editor, set({ connectorPath: path(80000) }));
    expectConflict(editor, proposal, "concurrent-edit", "element:edge");
  });

  it("conflicts when a committed routing change cleared the path a stale proposal bends", () => {
    const editor = connector();
    const proposal = set({ connectorPath: path(80000) });
    commit(editor, set({ routing: "straight" }));
    expectConflict(editor, proposal, "concurrent-edit", "element:edge");
  });

  it("conflicts on a routing change and a rename of the same connector", () => {
    const editor = connector();
    const proposal = set({ routing: "straight" });
    commit(editor, set({ name: "Human" }));
    expectConflict(editor, proposal, "concurrent-edit", "element:edge");
  });
});
