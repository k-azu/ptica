// Randomized undo and redo over every operation type. Each type needs a generator here, so a new operation fails this
// test until it joins the randomized checks (AGENTS.md: "Add new operations to the randomized undo and redo tests").
import Type from "typebox";
import { describe, expect, it } from "vitest";
import type { CustomElement, TableElement } from "./drawing-view.ts";
import { ExtensionRegistry } from "./extensions.ts";
import {
  applyOperation,
  createEmptyDeck,
  createFrame,
  createGroup,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextRun,
  customRenderSource,
  type Deck,
  Editor,
  insertText,
  locateElement,
  type Operation,
  validateDeck,
} from "./index.ts";
import { OPERATIONS } from "./operations.ts";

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

function sampleDeck(): Deck {
  const deck = createEmptyDeck();
  const custom: CustomElement = {
    type: "custom",
    id: "custom",
    name: "Custom",
    role: "none",
    description: "",
    frame: createFrame(0, 0, 1000000, 1000000),
    extension: EXTENSION,
    dataVersion: 1,
    data: { value: 0 },
    references: { assets: {}, elements: {} },
  };
  deck.slides.push(
    createSlide("s1", [
      createShape("title", "rect", createFrame(0, 0, 2000000, 400000), {
        text: createTextBody([createParagraph([createTextRun("Hello world")])]),
      }),
      createGroup("g", [
        createShape("g1", "rect", createFrame(0, 500000, 100000, 100000)),
        createShape("g2", "rect", createFrame(200000, 500000, 100000, 100000)),
      ]),
      createTable("t", createFrame(0, 1000000, 2000000, 1000000), 2, 2),
    ]),
    createSlide("s2", [custom]),
  );
  deck.assets.push(picture("picture"));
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
  setCustomFallback: (deck, rand) => {
    const custom = locateElement(deck, "custom")?.element as CustomElement | undefined;
    if (!custom) return [];
    return [
      rand() < 0.4 || !deck.assets.some((a) => a.id === "picture")
        ? { type: "setCustomFallback", elementId: custom.id, assetId: null, fallback: null }
        : {
            type: "setCustomFallback",
            elementId: custom.id,
            assetId: "picture",
            fallback: { assetKey: "preview", renderer: "1", source: customRenderSource(custom, deck, "1") },
          },
    ];
  },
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
  insertSlide: (deck, rand) => [
    { type: "insertSlide", index: Math.floor(rand() * (deck.slides.length + 1)), slide: createSlide(fresh(rand)) },
  ],
  deleteSlide: (deck, rand) => {
    const generated = deck.slides.filter((s) => s.id.startsWith("n"));
    return generated.length ? [{ type: "deleteSlide", slideId: pick(rand, generated).id }] : [];
  },
  moveSlide: (deck, rand) => [{ type: "moveSlide", slideId: pick(rand, deck.slides).id, index: Math.floor(rand() * deck.slides.length) }],
  setSlideProps: (deck, rand) => [
    { type: "setSlideProps", slideId: pick(rand, deck.slides).id, props: { hidden: pick(rand, [true, false, null]) } },
  ],
  insertElement: (deck, rand) => {
    const intoGroup = rand() < 0.3 && locateElement(deck, "g");
    return [
      {
        type: "insertElement",
        slideId: intoGroup ? deck.slides[locateElement(deck, "g")!.slideIndex]!.id : pick(rand, deck.slides).id,
        parentId: intoGroup ? "g" : null,
        index: 0,
        element: createShape(fresh(rand), "ellipse", createFrame(0, 0, 100000, 100000)),
      },
    ];
  },
  deleteElement: (deck, rand) => {
    const generated = generatedElements(deck);
    return generated.length ? [{ type: "deleteElement", elementId: pick(rand, generated) }] : [];
  },
  moveElement: (deck, rand) => {
    const generated = generatedElements(deck);
    return generated.length
      ? [{ type: "moveElement", elementId: pick(rand, generated), slideId: pick(rand, deck.slides).id, parentId: null, index: 0 }]
      : [];
  },
  setElementProps: (deck, rand) => {
    const group = locateElement(deck, "g")?.element;
    if (rand() < 0.4 && group?.type === "group") {
      // Replace the whole child list, as a proposal can.
      const children = structuredClone(group.children);
      children[0] = { ...children[0]!, name: fresh(rand) };
      return [{ type: "setElementProps", elementId: "g", props: { children } }];
    }
    return [{ type: "setElementProps", elementId: "title", props: { name: fresh(rand), description: fresh(rand) } }];
  },
  replaceText: (deck, rand) => insertText(deck, "title", Math.floor(rand() * 5), pick(rand, ["x", "あい", "\n"])),
  formatText: (_, rand) => [
    { type: "formatText", elementId: "title", from: 0, to: 3, style: { bold: rand() < 0.5, size: pick(rand, [1200, 2400]) } },
  ],
  setParagraphProps: (_, rand) => [
    { type: "setParagraphProps", elementId: "title", index: 0, props: { align: pick(rand, ["left", "center", "right"] as const) } },
  ],
  setTextBodyProps: (_, rand) => [
    { type: "setTextBodyProps", elementId: "title", props: { anchor: pick(rand, ["top", "middle", "bottom"] as const) } },
  ],
  setDeckProps: (deck, rand) => {
    switch (Math.floor(rand() * 4)) {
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
function generatedElements(deck: Deck): string[] {
  const ids: string[] = [];
  const visit = (list: readonly Deck["slides"][number]["elements"][number][]) => {
    for (const element of list) {
      if (element.id.startsWith("n")) ids.push(element.id);
      if (element.type === "group") visit(element.children);
    }
  };
  for (const slide of deck.slides) visit(slide.elements);
  return ids;
}

describe("undo and redo of every operation type", () => {
  it("has a generator for each operation type", () => {
    expect(Object.keys(generators).sort()).toEqual(Object.keys(OPERATIONS).sort());
  });

  /** Run random steps from one seed and check undo and redo. Returns the operation types that were committed. */
  function run(seed: number): Set<string> {
    const committed = new Set<string>();
    const rand = rng(seed);
    const editor = new Editor(sampleDeck(), {
      extensions: new ExtensionRegistry({
        elements: [{ id: EXTENSION, version: 1, schema: Type.Object({ value: Type.Number() }, { additionalProperties: false }) }],
      }),
    });
    const initial = editor.deck;
    // Operations delivered to a host as JSON reach the same document.
    let replica = JSON.parse(JSON.stringify(initial)) as Deck;
    editor.subscribe((event) => {
      for (const op of JSON.parse(JSON.stringify(event.operations)) as Operation[]) replica = applyOperation(replica, op).deck;
    });
    const types = Object.keys(generators) as (keyof typeof generators)[];
    for (let step = 0; step < 150; step++) {
      const type = pick(rand, types);
      const operations = generators[type](editor.deck, rand);
      if (!operations.length) continue;
      if (editor.transact({ operations }).ok) committed.add(type);
      expect(validateDeck(editor.deck).filter((d) => d.severity === "error")).toEqual([]);
    }
    const final = editor.deck;
    while (editor.canUndo) expect(editor.undo()?.ok).toBe(true);
    expect(editor.deck).toEqual(initial);
    while (editor.canRedo) expect(editor.redo()?.ok).toBe(true);
    expect(editor.deck).toEqual(final);
    expect(JSON.stringify(replica)).toBe(JSON.stringify(final));
    return committed;
  }

  it("restores the document exactly and commits every operation type", () => {
    const committed = new Set([1, 2, 3, 4, 5, 6].flatMap((seed) => [...run(seed)]));
    expect(Object.keys(OPERATIONS).filter((type) => !committed.has(type))).toEqual([]);
  });
});
