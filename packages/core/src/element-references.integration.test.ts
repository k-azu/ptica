// Every kind of reference from one element to another (elementReferences) is followed by each feature that reads
// references: validation, rebasing a proposal, copying elements and exporting custom elements as built-in ones. A new kind
// of reference needs a scenario here.

import {
  addConnector,
  type CustomElement,
  createEmptyDeck,
  createFrame,
  createGroup,
  createImage,
  createShape,
  createSlide,
  type Deck,
  duplicateElements,
  Editor,
  ExtensionRegistry,
  locateElement,
  type Operation,
  pasteElements,
  type SlideElement,
  validateDeck,
} from "@ptica/core/app-api";
import Type from "typebox";
import { describe, expect, it } from "vitest";
import type { ElementReference } from "./element-traits.ts";

const card = (id: string, x: number, elements: Record<string, string> = {}): CustomElement => ({
  type: "custom",
  id,
  name: "Card",
  role: "none",
  description: "",
  frame: createFrame(x, 0, 1000, 1000),
  extension: "test:card",
  dataVersion: 1,
  data: {},
  references: { assets: {}, elements },
});

const registry = () =>
  new ExtensionRegistry({
    elements: [
      {
        id: "test:card",
        version: 1,
        schema: Type.Object({}),
        // The built-in shape gets a new ID, so references to the card lose their element.
        toNative: (element, { allocateId }) => [createShape(allocateId(element.id), "rect", element.frame)],
      },
    ],
    groups: [{ id: "test:pair", version: 1, validate: () => [] }],
  });

const image = () => createImage("target", "img", createFrame(0, 0, 4000, 4000));

interface Scenario {
  /** The elements of slide "s" before the reference: the referring element and the element it will reference. */
  elements: () => SlideElement[];
  /** Operations that make the element "referrer" reference the element "target". */
  link: (deck: Deck) => Operation[];
  /** The IDs that the element "referrer" references. */
  read: (referrer: SlideElement) => string[];
  /** The code of the validation error when the referenced element is missing. */
  missing: string;
  /** Copying the referring element without its target: drops or keeps the reference. Undefined when the copy always holds both. */
  copyAlone?: "dropped" | "kept";
  /** Pasting the referring element without its target into another document. */
  pasteAlone?: "dropped" | "rejected";
  /** Exporting when the target is a custom element that becomes a built-in one under a new ID. Undefined when the target cannot be one. */
  exportConverted?: { code: string } | "rejected";
}

const scenarios: Record<ElementReference["kind"], Scenario> = {
  connection: {
    elements: () => [card("target", 0), createShape("other", "rect", createFrame(4000, 0, 1000, 1000))],
    link: (deck) => addConnector(deck, "referrer", "target", "other"),
    read: (el) =>
      el.type === "shape" ? [el.connections?.start?.elementId, el.connections?.end?.elementId].filter((id) => id !== undefined) : [],
    missing: "invalid-connection",
    copyAlone: "dropped",
    pasteAlone: "dropped",
    exportConverted: { code: "custom-connection-detached" },
  },
  attachment: {
    elements: () => [image(), createShape("referrer", "rect", createFrame(1000, 1000, 1000, 1000))],
    link: () => [
      {
        type: "setElementProps",
        elementId: "referrer",
        props: { attachedTo: { elementId: "target", region: { x: 25000, y: 25000, width: 25000, height: 25000 } } },
      },
    ],
    read: (el) => (el.type === "shape" && el.attachedTo ? [el.attachedTo.elementId] : []),
    missing: "invalid-attachment",
    copyAlone: "dropped",
    pasteAlone: "dropped",
  },
  customReference: {
    elements: () => [card("target", 0)],
    link: () => [{ type: "insertElement", slideId: "s", parentId: null, index: 1, element: card("referrer", 2000, { anchor: "target" }) }],
    read: (el) => (el.type === "custom" ? Object.values(el.references.elements) : []),
    missing: "missing-element-reference",
    copyAlone: "kept",
    pasteAlone: "rejected",
    exportConverted: "rejected",
  },
  binding: {
    elements: () => [createGroup("referrer", [card("target", 0), createShape("second", "rect", createFrame(2000, 0, 1000, 1000))])],
    link: () => [
      {
        type: "setElementProps",
        elementId: "referrer",
        props: { binding: { extension: "test:pair", dataVersion: 1, data: {}, elements: { first: "target" } } },
      },
    ],
    read: (el) => (el.type === "group" ? Object.values(el.binding?.elements ?? {}) : []),
    missing: "missing-group-child",
    exportConverted: "rejected",
  },
};

function base(scenario: Scenario): Editor {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "img", kind: "image", mimeType: "image/png", uri: "memory:img", pixelWidth: 10, pixelHeight: 10 });
  deck.slides.push(createSlide("s", scenario.elements()), createSlide("t", []));
  return new Editor(deck, { extensions: registry() });
}

function linked(scenario: Scenario): Editor {
  const editor = base(scenario);
  const result = editor.transact({ operations: scenario.link(editor.deck) });
  expect(result.ok ? [] : result.errors).toEqual([]);
  return editor;
}

const element = (deck: Deck, id: string) => locateElement(deck, id)!.element;

/** The deck without the element "target", removed without the edit rules that would detach references to it. */
function withoutTarget(deck: Deck): Deck {
  const remove = (elements: SlideElement[]): SlideElement[] =>
    elements.filter((el) => el.id !== "target").map((el) => (el.type === "group" ? { ...el, children: remove(el.children) } : el));
  const copy = structuredClone(deck);
  for (const slide of copy.slides) slide.elements = remove(slide.elements);
  return copy;
}

describe.each(Object.entries(scenarios))("%s", (_kind, scenario) => {
  it("is valid with its target and refused by validation without it", () => {
    const { deck } = linked(scenario);
    expect(scenario.read(element(deck, "referrer"))).toContain("target");
    expect(validateDeck(deck).filter((d) => d.severity === "error")).toEqual([]);
    expect(validateDeck(withoutTarget(deck)).map((d) => d.code)).toContain(scenario.missing);
  });

  it("conflicts when a proposal makes the reference to an element a person deleted", () => {
    const editor = base(scenario);
    const baseVersion = editor.version;
    const operations = scenario.link(editor.deck);
    const deleted = editor.transact({ operations: [{ type: "deleteElement", elementId: "target" }] });
    expect(deleted.ok ? [] : deleted.errors).toEqual([]);
    const proposal = editor.propose({ baseVersion, operations });
    expect(proposal.errors).toEqual([]);
    expect(proposal.conflicts.map(({ code, target }) => ({ code, target }))).toEqual([
      { code: "target-deleted", target: "element:target" },
    ]);
  });

  it("points a copy of the referring element at the copy of its target", () => {
    const editor = linked(scenario);
    const ids = editor.deck.slides[0]!.elements.map((el) => el.id);
    const operations = duplicateElements(editor.deck, ids);
    const result = editor.transact({ operations });
    expect(result.ok ? [] : result.errors).toEqual([]);
    const copies = editor.deck.slides[0]!.elements.slice(ids.length);
    const copiedTarget = (element: SlideElement): string | undefined =>
      element.id.startsWith("target")
        ? element.id
        : element.type === "group"
          ? element.children.map(copiedTarget).find(Boolean)
          : undefined;
    const referrer = copies.find((el) => el.id.startsWith("referrer"))!;
    expect(scenario.read(referrer)).toContain(copies.map(copiedTarget).find(Boolean));
  });

  it.runIf(scenario.copyAlone)("drops or keeps the reference when the copy leaves out the target", () => {
    const editor = linked(scenario);
    const [op] = duplicateElements(editor.deck, ["referrer"]);
    const copy = op?.type === "insertElement" ? op.element : undefined;
    expect(scenario.read(copy!)).toEqual(scenario.copyAlone === "kept" ? ["target"] : []);
  });

  it.runIf(scenario.pasteAlone)("drops or refuses the reference when pasting into another document without the target", () => {
    const { deck: source } = linked(scenario);
    const target = base(scenario).deck;
    const paste = () => pasteElements(target, "t", source, ["referrer"]);
    if (scenario.pasteAlone === "rejected") expect(paste).toThrow(expect.objectContaining({ code: "external-element-reference" }));
    else {
      const op = paste().operations.find((op) => op.type === "insertElement");
      expect(op?.type === "insertElement" && scenario.read(op.element)).toEqual([]);
    }
  });

  it.runIf(scenario.exportConverted)("detaches or refuses the reference when its custom target is converted on export", () => {
    const { deck } = linked(scenario);
    const extensions = registry();
    const keepReferrer = (el: Readonly<CustomElement>) => el.id === "referrer";
    if (scenario.exportConverted === "rejected")
      expect(() => extensions.prepareForExport(deck, keepReferrer)).toThrow(expect.objectContaining({ code: "invalid-custom-export" }));
    else {
      const result = extensions.prepareForExport(deck, keepReferrer);
      expect(scenario.read(element(result.deck, "referrer"))).toEqual(["other"]);
      expect(result.diagnostics.map((d) => [d.severity, d.code])).toEqual([["warning", scenario.exportConverted!.code]]);
    }
  });
});

it("keeps an image attachment when exporting, since only custom elements are converted", () => {
  const { deck } = linked(scenarios.attachment);
  const result = registry().prepareForExport(deck, () => false);
  expect(scenarios.attachment.read(element(result.deck, "referrer"))).toEqual(["target"]);
  expect(result.diagnostics).toEqual([]);
});
