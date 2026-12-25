// Randomized undo and redo over every operation type. Each type needs a generator here, so a new operation fails this
// test until it joins the randomized checks (AGENTS.md: "Add new operations to the randomized undo and redo tests").
import { isDeepStrictEqual } from "node:util";
import {
  addConnector,
  addSlide,
  applyOperation,
  type Changes,
  type CustomElement,
  createEmptyDeck,
  createFrame,
  createGroup,
  createMasterLayout,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextRun,
  type Deck,
  duplicateMasterLayout,
  Editor,
  ExtensionRegistry,
  findSurface,
  getTextBody,
  insertText,
  isConnectionTarget,
  isSlide,
  locateElement,
  moveMasterLayout,
  type Operation,
  type SlideElement,
  setPlaceholderKind,
  setPlaceholderPrompt,
  surfaces,
  type TableElement,
  textLength,
  upsertSlideMaster,
  validateDeck,
} from "@ptica/core/engine";
import { OPERATIONS } from "@ptica/core/operations";
import Type from "typebox";
import { describe, expect, it } from "vitest";
import { changedSlideIds } from "./validate.ts";

function rng(seed: number) {
  return () => {
    seed = (seed * 1664525 + 1013904223) >>> 0;
    return seed / 2 ** 32;
  };
}

const EXTENSION = "test:coverage";
const picture = (id: string) => ({
  id,
  kind: "image" as const,
  mimeType: "image/png" as const,
  uri: `asset:${id}`,
  pixelWidth: 1,
  pixelHeight: 1,
});

const body = (text: string) => createTextBody([createParagraph([createTextRun(text)])]);
const customElement = (id: string): CustomElement => ({
  type: "custom",
  id,
  name: "Custom",
  role: "none",
  description: "",
  frame: createFrame(0, 0, 1000000, 1000000),
  extension: EXTENSION,
  dataVersion: 1,
  data: { value: 0 },
  references: { assets: {}, elements: {} },
  textSlots: { title: body("Slot") },
});

function sampleDeck(): Deck {
  let deck = createEmptyDeck();
  const table = createTable("t", createFrame(0, 1000000, 2000000, 1000000), 2, 2);
  for (const cell of table.cells) cell.text = body("Cell");
  deck.slides.push(
    createSlide("s1", [
      createShape("title", "rect", createFrame(0, 0, 2000000, 400000), {
        text: createTextBody([createParagraph([createTextRun("Hello world")])]),
      }),
      createGroup("g", [
        createShape("g1", "rect", createFrame(0, 500000, 100000, 100000)),
        createShape("g2", "rect", createFrame(200000, 500000, 100000, 100000)),
      ]),
      table,
      createShape("a", "rect", createFrame(3000000, 0, 500000, 500000)),
      createShape("b", "rect", createFrame(5000000, 1500000, 500000, 500000)),
    ]),
    createSlide("s2", [customElement("custom")]),
  );
  const text = createTextBody([createParagraph([createTextRun("Title")])]);
  const title = createShape("master-title", "rect", createFrame(0, 0, 2000000, 400000), { text, placeholder: { kind: "title" } });
  const background = { kind: "none" } as const;
  for (const op of upsertSlideMaster(deck, { id: "master", name: "Master", background, elements: [title] }))
    deck = applyOperation(deck, op).deck;
  for (const op of createMasterLayout(deck, "master", "layout", "Layout")) deck = applyOperation(deck, op).deck;
  for (const op of addSlide(deck, "s3", 2, "layout")) deck = applyOperation(deck, op).deck;
  deck.assets.push(picture("picture"));
  for (const op of addConnector(deck, "connector", "a", "b", "elbow")) deck = applyOperation(deck, op).deck;
  return deck;
}

type Generator = (deck: Deck, rand: () => number) => Operation[];

/** One generator per operation type. Fixture elements keep their IDs; generated ones start with "n". */
const generators: Record<keyof typeof OPERATIONS, Generator> = {
  setMetadata: (deck, rand) => [
    {
      type: "setMetadata",
      target: pick(rand, [
        { kind: "deck" },
        { kind: "slide", slideId: deck.slides[0]!.id },
        { kind: "element", elementId: "title" },
      ] as const),
      metadata: rand() < 0.3 ? null : { note: Math.floor(rand() * 100) },
    },
  ],
  setCustomData: (deck, rand) =>
    locateElement(deck, "custom")
      ? [{ type: "setCustomData", elementId: "custom", dataVersion: 1, data: { value: Math.floor(rand() * 1000) } }]
      : [],
  insertTableAxis: (deck, rand) => {
    const table = tableOf(deck);
    if (!table || table.rows.length >= 5) return [];
    const id = fresh(rand);
    return [
      {
        type: "insertTableAxis",
        elementId: table.id,
        axis: "row",
        axisId: `${id}r`,
        beforeId: rand() < 0.5 ? null : table.rows[0]!.id,
        cellIds: table.columns.map((_, i) => `${id}c${i}`),
        size: 200000,
      },
    ];
  },
  deleteTableAxis: (deck, rand) => {
    const table = tableOf(deck);
    return table && table.rows.length > 1
      ? [{ type: "deleteTableAxis", elementId: table.id, axis: "row", axisId: pick(rand, table.rows).id }]
      : [];
  },
  setTableAxisSize: (deck, rand) => {
    const table = tableOf(deck);
    return table
      ? [
          {
            type: "setTableAxisSize",
            elementId: table.id,
            axis: "column",
            axisId: pick(rand, table.columns).id,
            size: 100000 + Math.floor(rand() * 900000),
          },
        ]
      : [];
  },
  insertSlide: (deck, rand) => {
    const elements = rand() < 0.5 ? [createShape(fresh(rand), "rect", createFrame(0, 0, 100000, 100000))] : [];
    return [{ type: "insertSlide", index: Math.floor(rand() * (deck.slides.length + 1)), slide: createSlide(fresh(rand), elements) }];
  },
  // Generated slides, with or without elements.
  deleteSlide: (deck, rand) => {
    const generated = deck.slides.filter((s) => s.id.startsWith("n"));
    return generated.length ? [{ type: "deleteSlide", slideId: pick(rand, generated).id }] : [];
  },
  moveSlide: (deck, rand) => [{ type: "moveSlide", slideId: pick(rand, deck.slides).id, index: Math.floor(rand() * deck.slides.length) }],
  setSlideProps: (deck, rand) => [
    { type: "setSlideProps", slideId: pick(rand, deck.slides).id, props: { hidden: pick(rand, [true, false, null]) } },
  ],
  insertElement: (deck, rand) => {
    if (rand() < 0.3) {
      // A connector between two shapes of a slide. Later steps move and delete its ends.
      const targets = pick(rand, deck.slides).elements.filter(isConnectionTarget);
      if (targets.length >= 2) {
        const start = pick(rand, targets);
        const end = pick(
          rand,
          targets.filter((target) => target !== start),
        );
        return addConnector(deck, fresh(rand), start.id, end.id, pick(rand, ["straight", "elbow", "auto"] as const));
      }
    }
    const intoGroup = rand() < 0.3 && locateElement(deck, "g");
    const id = fresh(rand);
    const frame = createFrame(0, 0, 100000, 100000);
    // A shape, group, table or custom element. Later steps move and delete them.
    const element = pick(rand, [
      () => createShape(id, "ellipse", frame),
      () => createGroup(id, [createShape(`${id}a`, "rect", frame), createShape(`${id}b`, "rect", createFrame(200000, 0, 100000, 100000))]),
      () => createTable(id, frame, 2, 2),
      () => customElement(id),
    ])();
    return [
      {
        type: "insertElement",
        slideId: intoGroup ? locateElement(deck, "g")!.surface.id : pick(rand, surfaces(deck)).id,
        parentId: intoGroup ? "g" : null,
        index: 0,
        element,
      },
    ];
  },
  // Generated elements, usually a group, table or custom element when there is one.
  deleteElement: (deck, rand) => {
    const generated = generatedElements(deck);
    const containers = generated.filter((id) => locateElement(deck, id)!.element.type !== "shape");
    const from = containers.length && rand() < 0.7 ? containers : generated;
    return from.length ? [{ type: "deleteElement", elementId: pick(rand, from) }] : [];
  },
  // Generated elements, to the top of a slide, a layout or a master, or into a group.
  moveElement: (deck, rand) => {
    const generated = generatedElements(deck);
    if (!generated.length) return [];
    const elementId = pick(rand, generated);
    const groups = surfaces(deck).flatMap((slide) => groupsOf(slide.elements).map((group) => ({ slide, group })));
    if (rand() < 0.4 && groups.length) {
      const { slide, group } = pick(rand, groups);
      const index = Math.floor(rand() * (group.children.length + 1));
      return [{ type: "moveElement", elementId, slideId: slide.id, parentId: group.id, index }];
    }
    return [{ type: "moveElement", elementId, slideId: pick(rand, surfaces(deck)).id, parentId: null, index: 0 }];
  },
  setElementProps: (deck, rand) => {
    const connectorsOf = (slide: Deck["slides"][number]) =>
      slide.elements.filter((element) => element.type === "shape" && element.connections !== undefined);
    const linked = deck.slides.filter((slide) => connectorsOf(slide).length);
    const slide = pick(rand, linked.length && rand() < 0.8 ? linked : deck.slides);
    const connectors = connectorsOf(slide);
    if (rand() < 0.5) {
      // Move or resize a shape, usually one that a connector ends at, so the transaction updates the connector.
      const ends = new Set(
        connectors.flatMap((c) => (c.type === "shape" ? Object.values(c.connections ?? {}) : []).map((r) => r.elementId)),
      );
      const targets = slide.elements.filter(isConnectionTarget);
      const connected = targets.filter((target) => ends.has(target.id));
      if (targets.length) {
        const frame = createFrame(Math.floor(rand() * 6000000), Math.floor(rand() * 4000000), 100000 + Math.floor(rand() * 900000), 100000);
        return [
          { type: "setElementProps", elementId: pick(rand, connected.length && rand() < 0.8 ? connected : targets).id, props: { frame } },
        ];
      }
    }
    if (rand() < 0.1 && connectors.length)
      return [{ type: "setElementProps", elementId: pick(rand, connectors).id, props: { connections: null } }];
    const group = locateElement(deck, "g")?.element;
    if (rand() < 0.4 && group?.type === "group") {
      // Replace the whole child list, as a proposal can.
      const children = structuredClone(group.children);
      children[0] = { ...children[0]!, name: fresh(rand) };
      return [{ type: "setElementProps", elementId: "g", props: { children } }];
    }
    if (rand() < 0.5) {
      // The layout follows its master, and the slide follows the layout.
      const frame = createFrame(Math.floor(rand() * 6000000), 0, 2000000, 400000);
      const placeholder = pick(rand, [deck.masters![0]!, deck.masterLayouts![0]!]).elements.find((element) => element.placeholder);
      if (placeholder && rand() < 0.2) {
        // Only the text of a body has list levels.
        const level = placeholder.placeholder!.kind === "body" ? pick(rand, [0, 2]) : 0;
        return setPlaceholderPrompt(deck, placeholder.id, pick(rand, ["", fresh(rand)]), level);
      }
      if (placeholder && rand() < 0.3)
        return setPlaceholderKind(deck, placeholder.id, placeholder.placeholder!.kind === "title" ? "body" : "title");
      if (placeholder) return [{ type: "setElementProps", elementId: placeholder.id, props: { frame } }];
    }
    return [{ type: "setElementProps", elementId: "title", props: { name: fresh(rand), description: fresh(rand) } }];
  },
  replaceText: (deck, rand) => {
    const target = textTarget(deck, rand);
    const at = Math.floor(rand() * (target.length + 1));
    return insertText(deck, target, at, pick(rand, ["x", "あい", "\n"]));
  },
  formatText: (deck, rand) => {
    const { length, ...target } = textTarget(deck, rand);
    return [
      { type: "formatText", ...target, from: 0, to: Math.min(3, length), style: { bold: rand() < 0.5, size: pick(rand, [1200, 2400]) } },
    ];
  },
  setParagraphProps: (deck, rand) => {
    const { length: _, ...target } = textTarget(deck, rand);
    return [{ type: "setParagraphProps", ...target, index: 0, props: { align: pick(rand, ["left", "center", "right"] as const) } }];
  },
  setTextBodyProps: (deck, rand) => {
    const { length: _, ...target } = textTarget(deck, rand);
    return [{ type: "setTextBodyProps", ...target, props: { anchor: pick(rand, ["top", "middle", "bottom"] as const) } }];
  },
  setDeckProps: (deck, rand) => {
    const layout = pick(rand, deck.masterLayouts!).id;
    const copies = deck.masterLayouts!.length;
    switch (Math.floor(rand() * 5)) {
      case 3:
        if (copies < 4 || rand() < 0.3) return duplicateMasterLayout(deck, layout, fresh(rand), fresh(rand));
        return moveMasterLayout(deck, layout, layout === deck.masterLayouts![0]!.id ? 1 : -1);
      case 0:
        return [{ type: "setDeckProps", props: { strictFirstAndLastChars: pick(rand, [true, false, null]) } }];
      case 1:
        return [{ type: "setDeckProps", props: { slideSize: { cx: pick(rand, [12192000, 9144000]), cy: 6858000 } } }];
      case 2:
        return [{ type: "setDeckProps", props: { theme: { ...deck.theme, name: fresh(rand) } } }];
      default:
        return [
          {
            type: "setDeckProps",
            props: {
              headerFooter:
                rand() < 0.3
                  ? null
                  : { footer: { enabled: rand() < 0.5, text: fresh(rand) }, date: { enabled: false, mode: "auto", text: "" } },
            },
          },
        ];
    }
  },
  insertAsset: (deck, rand) => [{ type: "insertAsset", index: deck.assets.length, asset: picture(fresh(rand)) }],
  deleteAsset: (deck, rand) => {
    const generated = deck.assets.filter((a) => a.id.startsWith("n"));
    return generated.length ? [{ type: "deleteAsset", assetId: pick(rand, generated).id }] : [];
  },
};

function pick<T>(rand: () => number, items: readonly T[]): T {
  return items[Math.floor(rand() * items.length)]!;
}
function fresh(rand: () => number): string {
  return `n${Math.floor(rand() * 1e9)}`;
}
function tableOf(deck: Deck): TableElement | undefined {
  const table = locateElement(deck, "t")?.element;
  return table?.type === "table" ? table : undefined;
}
/** The title, that of the master, a cell of the fixture table or the text slot of the fixture custom element. */
function textTarget(deck: Deck, rand: () => number): { elementId: string; cellId?: string; textSlot?: string; length: number } {
  const table = tableOf(deck);
  const target = pick(rand, [
    { elementId: "title" },
    { elementId: "master-title" },
    ...(table ? [{ elementId: table.id, cellId: pick(rand, table.cells).id }] : []),
    ...(locateElement(deck, "custom") ? [{ elementId: "custom", textSlot: "title" }] : []),
  ]);
  return { ...target, length: textLength(getTextBody(deck, target.elementId, target.cellId, target.textSlot)) };
}
function groupsOf(list: readonly SlideElement[]): Extract<SlideElement, { type: "group" }>[] {
  return list.flatMap((element) => (element.type === "group" ? [element, ...groupsOf(element.children)] : []));
}
function generatedElements(deck: Deck): string[] {
  const ids: string[] = [];
  const visit = (list: readonly Deck["slides"][number]["elements"][number][]) => {
    for (const element of list) {
      if (element.id.startsWith("n")) ids.push(element.id);
      if (element.type === "group") visit(element.children);
    }
  };
  for (const { elements } of surfaces(deck)) visit(elements);
  return ids;
}

/**
 * The shapes of a committed transaction that the generators aim at beyond the operation types: text in table cells and
 * text slots, moves into a group, deletions of groups, tables, custom elements and slides that hold elements, and edits
 * of what is on a layout or a master.
 */
function shapesOf(before: Deck, operations: readonly Operation[]): string[] {
  return operations.flatMap((op): string[] => {
    const place =
      "elementId" in op ? locateElement(before, op.elementId)?.surface : "parentId" in op ? findSurface(before, op.slideId) : undefined;
    if (place && !isSlide(place)) return [`${op.type} on a ${"masterId" in place ? "layout" : "master"}`];
    if ("cellId" in op && op.cellId !== undefined) return ["cell text"];
    if ("textSlot" in op && op.textSlot !== undefined) return ["slot text"];
    if (op.type === "moveElement" && op.parentId !== null) return ["move into group"];
    if (op.type === "deleteElement") return [`delete ${locateElement(before, op.elementId)!.element.type}`];
    if (op.type === "deleteSlide" && before.slides.find((slide) => slide.id === op.slideId)!.elements.length)
      return ["delete slide with elements"];
    return [];
  });
}
const SHAPES = [
  "cell text",
  "slot text",
  "move into group",
  "delete group",
  "delete table",
  "delete custom",
  "delete slide with elements",
  ...["insertElement", "moveElement", "deleteElement", "setElementProps"].flatMap((type) => [`${type} on a layout`, `${type} on a master`]),
  "replaceText on a master",
];

/**
 * The slides and elements whose objects differ between two versions of a document, without the children of a group,
 * which are not its own. An element that changes slides or groups differs. The slides come from changedSlideIds, which
 * also picks the slides that the editor validates after an edit.
 */
function identityDifferences(before: Deck, after: Deck) {
  type Place = { element: SlideElement; slide: string; parent: string | null };
  const places = (deck: Deck) => {
    const out = new Map<string, Place>();
    const visit = (list: readonly SlideElement[], slide: string, parent: string | null) => {
      for (const element of list) {
        out.set(element.id, { element, slide, parent });
        if (element.type === "group") visit(element.children, slide, element.id);
      }
    };
    for (const slide of deck.slides) visit(slide.elements, slide.id, null);
    return out;
  };
  const own = (element: SlideElement) => Object.entries(element).filter(([key]) => !(element.type === "group" && key === "children"));
  const sameOwn = (a: SlideElement, b: SlideElement) => {
    const [x, y] = [own(a), own(b)];
    return x.length === y.length && x.every(([key, value]) => (b as unknown as Record<string, unknown>)[key] === value);
  };
  const [a, b] = [places(before), places(after)];
  const elements = [...new Set([...a.keys(), ...b.keys()])].filter((id) => {
    const [x, y] = [a.get(id), b.get(id)];
    return !x || !y || x.slide !== y.slide || x.parent !== y.parent || !sameOwn(x.element, y.element);
  });
  /** The groups that hold an element in either version. */
  const groups = (id: string) => {
    const out: string[] = [];
    for (const at of [a, b]) for (let parent = at.get(id)?.parent; parent; parent = at.get(parent)?.parent) out.push(parent);
    return out;
  };
  return { slides: changedSlideIds(before, after), elements, groups };
}

/**
 * Hosts redraw, measure and validate only what changes names, so it must name every slide and element whose object
 * changed. A group stands for the elements in it, as hosts measure them again when it changes. A change to every slide
 * names none. A change to the slides alone or to their order keeps every other value of the deck, and a change to the
 * slides alone keeps their order.
 */
function expectCovered(before: Deck, after: Deck, changes: Changes) {
  if (changes.scope === "all") return;
  const differences = identityDifferences(before, after);
  expect(differences.slides.filter((id) => !changes.slides.includes(id))).toEqual([]);
  const named = (id: string) => [id, ...differences.groups(id)].some((element) => changes.elements.includes(element));
  expect(differences.elements.filter((id) => !named(id))).toEqual([]);
  if (changes.scope === "deck") return;
  const keys = new Set([...Object.keys(before), ...Object.keys(after)]);
  expect([...keys].filter((key) => key !== "slides" && before[key as keyof Deck] !== after[key as keyof Deck])).toEqual([]);
  if (changes.scope === "slides") expect(after.slides.map((slide) => slide.id)).toEqual(before.slides.map((slide) => slide.id));
}

describe("undo and redo of every operation type", () => {
  it("has a generator for each operation type", () => {
    expect(Object.keys(generators).sort()).toEqual(Object.keys(OPERATIONS).sort());
  });

  /**
   * Run random steps from one seed and check undo and redo. Some steps share a mergeKey, so one undo step can hold several
   * transactions. Returns the operation types and shapes that were committed and what the run exercised.
   */
  function run(seed: number) {
    const committed = new Set<string>();
    const shapes = new Set<string>();
    let connectorUpdates = 0;
    let merged = 0;
    const rand = rng(seed);
    const editor = new Editor(sampleDeck(), {
      extensions: new ExtensionRegistry({
        elements: [{ id: EXTENSION, version: 1, schema: Type.Object({ value: Type.Number() }, { additionalProperties: false }) }],
      }),
    });
    const initial = editor.deck;
    // Operations delivered to a host as JSON reach the same document.
    let replica = JSON.parse(JSON.stringify(initial)) as Deck;
    let delivered: readonly Operation[] = [];
    editor.subscribe((event) => {
      delivered = event.operations;
      for (const op of JSON.parse(JSON.stringify(event.operations)) as Operation[]) replica = applyOperation(replica, op).deck;
    });
    // The document after each undo step, oldest first.
    const steps: Deck[] = [initial];
    let lastKey: string | undefined;
    const types = Object.keys(generators) as (keyof typeof generators)[];
    for (let step = 0; step < 150; step++) {
      const type = pick(rand, types);
      const operations = generators[type](editor.deck, rand);
      if (!operations.length) continue;
      const mergeKey = rand() < 0.3 ? pick(rand, ["drag", "typing"]) : undefined;
      const version = editor.version;
      const before = editor.deck;
      const result = editor.transact({ operations, ...(mergeKey ? { mergeKey } : {}) });
      if (result.ok) {
        committed.add(type);
        for (const shape of shapesOf(before, operations)) shapes.add(shape);
        expectCovered(before, editor.deck, result.changes);
      }
      expect(validateDeck(editor.deck).filter((d) => d.severity === "error")).toEqual([]);
      if (editor.version === version) continue;
      const requested = new Set(operations.map((op) => ("elementId" in op ? op.elementId : undefined)));
      if (delivered.some((op) => op.type === "setElementProps" && !requested.has(op.elementId))) connectorUpdates++;
      if (mergeKey && mergeKey === lastKey) {
        steps[steps.length - 1] = editor.deck;
        merged++;
      } else steps.push(editor.deck);
      lastKey = mergeKey;
    }
    const final = editor.deck;
    // Compare cheaply, and with toEqual only when the documents differ, to show the difference.
    const expectDeck = (expected: Deck) => {
      if (!isDeepStrictEqual(editor.deck, expected)) expect(editor.deck).toEqual(expected);
    };
    const expectStep = (step: () => ReturnType<Editor["undo"]>) => {
      const before = editor.deck;
      const result = step();
      expect(result?.ok).toBe(true);
      if (result?.ok) expectCovered(before, editor.deck, result.changes);
    };
    for (let i = steps.length - 1; i > 0; i--) {
      expectDeck(steps[i]!);
      expectStep(() => editor.undo());
    }
    expect(editor.deck).toEqual(initial);
    expect(editor.canUndo).toBe(false);
    for (const expected of steps.slice(1)) {
      expectStep(() => editor.redo());
      expectDeck(expected);
    }
    expect(editor.canRedo).toBe(false);
    expect(editor.deck).toEqual(final);
    expect(JSON.stringify(replica)).toBe(JSON.stringify(final));
    return { committed, shapes, connectorUpdates, merged };
  }

  // Six seeds of 150 random transactions, each validated, then a full undo and redo: about 0.8 s alone and over 1 s
  // beside other test files. The work is the test, so it has its own timeout.
  it("restores the document exactly and commits every operation type and shape", { timeout: 15_000 }, () => {
    const runs = [1, 2, 3, 4, 5, 7].map(run);
    const committed = new Set(runs.flatMap((r) => [...r.committed]));
    expect(Object.keys(OPERATIONS).filter((type) => !committed.has(type))).toEqual([]);
    const shapes = new Set(runs.flatMap((r) => [...r.shapes]));
    expect(SHAPES.filter((shape) => !shapes.has(shape))).toEqual([]);
    // The seeds also reach connectors that follow their ends and undo steps that hold several transactions. A change to
    // the generators that stops reaching them fails here.
    expect(runs.reduce((sum, r) => sum + r.connectorUpdates, 0)).toBeGreaterThan(5);
    expect(runs.reduce((sum, r) => sum + r.merged, 0)).toBeGreaterThan(5);
  });
});
