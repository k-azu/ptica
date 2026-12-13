// Randomized check of the main promise of proposals: accepting a stale proposal keeps every concurrent human change it
// did not also make, a conflict leaves the document unchanged, and undo restores the document before the accept.
import { isDeepStrictEqual } from "node:util";
import { describe, expect, it } from "vitest";
import {
  applyOperation,
  changeTableAxis,
  createEmptyDeck,
  createFrame,
  createGroup,
  createImage,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextRun,
  type Deck,
  Editor,
  insertText,
  moveBy,
  type Operation,
  resizeTableAxis,
  type SlideElement,
  setTableCellProps,
} from "./index.ts";

function rng(seed: number) {
  return () => {
    seed = (seed * 1664525 + 1013904223) >>> 0;
    return seed / 2 ** 32;
  };
}

const text = (value: string) => createTextBody([createParagraph([createTextRun(value)])]);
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

function sampleDeck(): Deck {
  const deck = createEmptyDeck();
  const inner = createGroup("h", [createShape("c", "rect", createFrame(400000, 0, 100000, 100000), { text: text("Inner") })]);
  deck.slides.push(
    createSlide("s1", [
      createGroup("g", [
        createShape("a", "rect", createFrame(0, 0, 100000, 100000)),
        createShape("b", "rect", createFrame(200000, 0, 100000, 100000), { text: text("Body") }),
        inner,
      ]),
      createShape("x", "rect", createFrame(0, 300000, 100000, 100000), { text: text("Title") }),
      createShape("edge", "line", createFrame(0, 600000, 100000, 100000), { routing: "elbow", connectorPath: path(50000) }),
    ]),
    createSlide("s2", [createShape("y", "ellipse", createFrame(0, 0, 100000, 100000))]),
  );
  return deck;
}

interface Located {
  element: SlideElement;
  slide: string;
  parent: string | null;
}

function elements(deck: Deck): Map<string, Located> {
  const map = new Map<string, Located>();
  const visit = (list: readonly SlideElement[], slide: string, parent: string | null) => {
    for (const element of list) {
      map.set(element.id, { element, slide, parent });
      if (element.type === "group") visit(element.children, slide, element.id);
    }
  };
  for (const slide of deck.slides) visit(slide.elements, slide.id, null);
  return map;
}

/** One value per element property, with an element's place and existence as properties of their own. Children are elements. */
function value(map: Map<string, Located>, key: string): unknown {
  const [id, prop] = key.split("\0") as [string, string];
  const found = map.get(id);
  if (prop === "exists") return !!found;
  if (!found) return undefined;
  if (prop === "place") return [found.slide, found.parent];
  return (found.element as unknown as Record<string, unknown>)[prop];
}

/** Keys of the element properties that differ between two documents. */
function changed(before: Deck, after: Deck): Set<string> {
  const a = elements(before);
  const b = elements(after);
  const keys = new Set<string>();
  for (const id of new Set([...a.keys(), ...b.keys()])) {
    // An element that exists on one side only differs in its existence and place, not in each property.
    const both = a.has(id) && b.has(id);
    const props = new Set(["exists", "place", ...(both ? [...Object.keys(a.get(id)!.element), ...Object.keys(b.get(id)!.element)] : [])]);
    props.delete("children");
    for (const prop of props) {
      const key = `${id}\0${prop}`;
      if (!isDeepStrictEqual(value(a, key), value(b, key))) keys.add(key);
    }
  }
  return keys;
}

/** A valid edit of the document as it is. Each call returns operations for one step. */
function randomEdit(deck: Deck, rand: () => number, prefix: string): Operation[] {
  const pick = <T>(xs: readonly T[]): T => xs[Math.floor(rand() * xs.length)]!;
  const all = [...elements(deck).values()];
  const top = all.filter((e) => e.parent === null && e.element.id !== "edge");
  const texts = all.filter((e) => e.element.type === "shape" && e.element.text);
  const groups = all.filter((e) => e.element.type === "group");
  const edge = all.find((e) => e.element.id === "edge")?.element;
  const id = () => `${prefix}${Math.floor(rand() * 1e9)}`;
  switch (Math.floor(rand() * 10)) {
    case 0:
      return all.length ? [{ type: "setElementProps", elementId: pick(all).element.id, props: { name: id() } }] : [];
    case 1:
      return top.length ? moveBy(deck, [pick(top).element.id], Math.floor(rand() * 10000), 0) : [];
    case 2: {
      if (!texts.length) return [];
      const target = pick(texts).element;
      return insertText(deck, target.id, 0, "z");
    }
    case 3: {
      const candidates = all.filter((e) => e.element.id !== "edge");
      return candidates.length > 2 ? [{ type: "deleteElement", elementId: pick(candidates).element.id }] : [];
    }
    case 4: {
      const parent = groups.length && rand() < 0.5 ? pick(groups) : undefined;
      return [
        {
          type: "insertElement",
          slideId: parent?.slide ?? pick(deck.slides).id,
          parentId: parent?.element.id ?? null,
          index: 0,
          element: createShape(id(), "rect", createFrame(0, 0, 100000, 100000)),
        },
      ];
    }
    case 5: {
      const movable = all.filter((e) => e.element.type === "shape" && e.element.id !== "edge");
      return movable.length ? [{ type: "moveElement", elementId: pick(movable).element.id, slideId: "s2", parentId: null, index: 0 }] : [];
    }
    case 6: {
      const target = groups.length ? pick(groups).element : undefined;
      if (target?.type !== "group" || !target.children.length) return [];
      const children = structuredClone(target.children);
      const child = Math.floor(rand() * children.length);
      children[child] = { ...children[child]!, name: id() };
      return [{ type: "setElementProps", elementId: target.id, props: { children } }];
    }
    case 7:
      return edge ? [{ type: "setElementProps", elementId: "edge", props: { routing: pick(["straight", "elbow"] as const) } }] : [];
    case 8:
      return edge
        ? [{ type: "setElementProps", elementId: "edge", props: { connectorPath: path(10000 + Math.floor(rand() * 80000)) } }]
        : [];
    default:
      return all.length ? [{ type: "setElementProps", elementId: pick(all).element.id, props: { description: id() } }] : [];
  }
}

/** Build a few valid edit steps from a document, as an agent reading that version would. */
function edits(deck: Deck, rand: () => number, prefix: string, steps: number): { operations: Operation[]; after: Deck } {
  const operations: Operation[] = [];
  let after = deck;
  for (let i = 0; i < steps; i++) {
    const step = randomEdit(after, rand, prefix);
    try {
      let next = after;
      for (const op of step) next = applyOperation(next, op).deck;
      after = next;
      operations.push(...step);
    } catch {
      // Skip a step that the current document does not allow, such as a no-op edit.
    }
  }
  return { operations, after };
}

describe("stale proposals and concurrent human edits", () => {
  it.each(Array.from({ length: 40 }, (_, i) => i + 1))("keep every change only one side made (seed %i)", (seed) => {
    const rand = rng(seed);
    let accepted = 0;
    let conflicted = 0;
    for (let trial = 0; trial < 40; trial++) {
      const editor = new Editor(sampleDeck());
      const base = editor.deck;
      const proposal = edits(base, rand, "p", 1 + Math.floor(rand() * 2));
      if (!proposal.operations.length) continue;
      for (let step = 0, steps = 1 + Math.floor(rand() * 3); step < steps; step++) {
        const operations = randomEdit(editor.deck, rand, "h");
        if (operations.length) editor.transact({ operations, origin: "user" });
      }
      const current = editor.deck;
      const version = editor.version;
      const result = editor.accept(editor.propose({ baseVersion: 0, operations: proposal.operations }));
      if (!result.ok) {
        conflicted++;
        expect(editor.deck).toBe(current);
        continue;
      }
      accepted++;
      const merged = editor.deck;
      const human = changed(base, current);
      const proposed = changed(base, proposal.after);
      const views = { current: elements(current), proposed: elements(proposal.after), merged: elements(merged) };
      // Deleting a group deletes what is inside it when the proposal is accepted, so a child that a person moved out
      // stays where they put it. Elements the proposal names itself have no such exception.
      const named = new Set(proposal.operations.flatMap((op) => ("elementId" in op ? [op.elementId] : [])));
      const movedOut = (id: string, prop: string) =>
        (prop === "place" || prop === "exists") &&
        !named.has(id) &&
        human.has(`${id}\0place`) &&
        isDeepStrictEqual(value(views.merged, `${id}\0place`), value(views.current, `${id}\0place`));
      for (const key of human) {
        const [id, prop] = key.split("\0") as [string, string];
        // Text edits at different places in the same text merge, and so do changes to the same value. Otherwise a change
        // both sides made must conflict.
        const agreed = [views.proposed, views.merged].every((view) => isDeepStrictEqual(value(view, key), value(views.current, key)));
        if (proposed.has(key)) expect(prop === "text" || agreed || movedOut(id, prop), `both sides changed ${id}.${prop}`).toBe(true);
        else expect(value(views.merged, key), `lost human change ${id}.${prop}`).toEqual(value(views.current, key));
      }
      for (const key of proposed) {
        const [id, prop] = key.split("\0") as [string, string];
        if (!human.has(key) && !movedOut(id, prop))
          expect(value(views.merged, key), `lost proposed change ${id}.${prop}`).toEqual(value(views.proposed, key));
      }
      // Accepting a proposal that changes nothing in the current document records no history entry.
      if (editor.version === version) continue;
      expect(editor.undo()?.ok).toBe(true);
      expect(editor.deck).toEqual(current);
    }
    // Both outcomes must occur for the seed to exercise anything.
    expect(accepted).toBeGreaterThan(0);
    expect(conflicted).toBeGreaterThan(0);
  });
});

function tableDeck() {
  const deck = createEmptyDeck();
  for (const id of ["original", "replacement", "spare"])
    deck.assets.push({ id, kind: "image", mimeType: "image/png", uri: `asset:${id}`, pixelWidth: 100, pixelHeight: 100 });
  const photo = createImage("photo", "original", createFrame(0, 0, 100000, 100000));
  deck.slides.push(
    createSlide("s", [createTable("t", createFrame(0, 0, 2000000, 1000000), 2, 2), createGroup("outer", [createGroup("inner", [photo])])]),
    createSlide("other"),
  );
  return deck;
}

describe("concurrent table, metadata and image edits", () => {
  const swap: Operation = { type: "setElementProps", elementId: "photo", props: { assetId: "replacement" } };
  const move: Operation = { type: "moveElement", elementId: "outer", parentId: null, slideId: "other", index: 0 };
  const cellMetadata: Operation = {
    type: "setMetadata",
    target: { kind: "tableCell", elementId: "t", cellId: "t.r0c0" },
    metadata: { source: "import" },
  };

  // Split independent edits between a proposal and several human transactions. The result must match
  // committing the proposal first and then applying the human edits without running rebase.
  it.each(Array.from({ length: 32 }, (_, i) => i + 1))("preserves both sides and exact history (seed %i)", (seed) => {
    const rand = rng(seed);
    const deck = tableDeck();
    const operations: Operation[] = [
      ...resizeTableAxis(deck, "t", "row", 0, 650000),
      ...resizeTableAxis(deck, "t", "column", 1, 1400000),
      ...insertText(deck, "t", 0, "First", "t.r0c0"),
      ...insertText(deck, "t", 0, "Last", "t.r1c1"),
      cellMetadata,
      { type: "setMetadata", target: { kind: "tableRow", elementId: "t", rowId: "t.row0" }, metadata: { header: true } },
      { type: "setMetadata", target: { kind: "tableColumn", elementId: "t", columnId: "t.col1" }, metadata: { unit: "kg" } },
      { type: "setMetadata", target: { kind: "element", elementId: "photo" }, metadata: { credit: "Team" } },
      swap,
      move,
      { type: "deleteAsset", assetId: "spare" },
    ];
    for (let i = operations.length - 1; i > 0; i--) {
      const j = Math.floor(rand() * (i + 1));
      [operations[i], operations[j]] = [operations[j]!, operations[i]!];
    }
    const human = operations.splice(2 + Math.floor(rand() * (operations.length - 3)));
    const expected = new Editor(deck);
    expect(expected.transact({ operations }).ok).toBe(true);
    expect(expected.transact({ operations: human }).ok).toBe(true);

    const editor = new Editor(deck);
    const pending = editor.propose({ baseVersion: 0, operations });
    expect(pending.preview).not.toBeNull();
    for (const op of human) expect(editor.transact({ operations: [op], origin: "user" }).ok).toBe(true);
    const before = editor.deck;
    expect(editor.accept(pending).ok).toBe(true);
    expect(editor.deck).toStrictEqual(expected.deck);
    expect(editor.undo()?.ok).toBe(true);
    expect(editor.deck).toStrictEqual(before);
    expect(editor.redo()?.ok).toBe(true);
    expect(editor.deck).toStrictEqual(expected.deck);
  });

  const deck = tableDeck();
  const remove: Operation[] = [{ type: "deleteAsset", assetId: "replacement" }];
  const fill = setTableCellProps(deck, "t", "t.r1c1", {
    fill: { kind: "image", assetId: "replacement", crop: { left: 0, right: 0, top: 0, bottom: 0 } },
  });
  const replaceGroup: Operation[] = [
    {
      type: "setElementProps",
      elementId: "outer",
      props: { children: [createGroup("inner", [createImage("photo", "replacement", createFrame(0, 0, 100000, 100000))])] },
    },
  ];
  const conflicts: [string, Operation[], Operation[]][] = [
    ["row deletion and cell metadata", changeTableAxis(deck, "t", "row", 0, "delete"), [cellMetadata]],
    ["column insertion and cell text", changeTableAxis(deck, "t", "column", 0, "insert"), insertText(deck, "t", 0, "Title", "t.r0c0")],
    ["asset deletion and nested image", remove, replaceGroup],
    ["asset deletion and image replacement", remove, [swap]],
    ["asset deletion and cell fill", remove, fill],
  ];
  // A replaced list holds every cell or descendant, so a stale proposal that replaces it conflicts with any change to the
  // table or group. A person's replacement is a concurrent change like any other, judged by the values it changed.
  const replacements: [string, Operation[], Operation[]][] = [
    ["cell replacement and metadata", fill, [cellMetadata]],
    ["cell replacement and text", fill, insertText(deck, "t", 0, "Title", "t.r0c0")],
    ["nested replacement and group move", replaceGroup, [move]],
    [
      "nested replacement and child metadata",
      replaceGroup,
      [{ type: "setMetadata", target: { kind: "element", elementId: "photo" }, metadata: { credit: "Team" } }],
    ],
  ];
  const input = (proposed: Operation[]) => ({
    baseVersion: 0,
    operations: [{ type: "setMetadata" as const, target: { kind: "deck" as const }, metadata: { reviewed: true } }, ...proposed],
  });
  function expectRejected(human: Operation[], proposed: Operation[]) {
    const editor = new Editor(deck);
    const base = editor.deck;
    const pending = editor.propose(input(proposed));
    expect(pending.preview).not.toBeNull();
    expect(editor.transact({ operations: human }).ok).toBe(true);
    const before = editor.deck;
    const rebased = editor.propose(input(proposed));
    expect(rebased.errors).toEqual([]);
    expect(rebased.conflicts).toContainEqual(expect.objectContaining({ index: 1 }));
    expect(editor.accept(pending).ok).toBe(false);
    expect(editor.deck).toBe(before);
    expect(editor.version).toBe(1);
    expect(editor.undo()?.ok).toBe(true);
    expect(editor.deck).toStrictEqual(base);
  }
  it.each(conflicts)("rejects both orders atomically for %s", (_, a, b) => {
    expectRejected(a, b);
    expectRejected(b, a);
  });
  it.each(replacements)("rejects a stale proposal for %s, and merges the other order by value", (_, replacement, edit) => {
    expectRejected(edit, replacement);
    const expected = new Editor(deck);
    expect(expected.transact({ operations: replacement }).ok).toBe(true);
    expect(expected.transact({ operations: input(edit).operations }).ok).toBe(true);
    const editor = new Editor(deck);
    const pending = editor.propose(input(edit));
    expect(editor.transact({ operations: replacement }).ok).toBe(true);
    expect(editor.accept(pending).ok).toBe(true);
    expect(editor.deck).toStrictEqual(expected.deck);
  });
});
