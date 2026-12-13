// Randomized check that rebasing judges values, not operations (promises 2, 3 and 6 of
// proposal-contract.integration.test.ts). Random human histories, with undo and redo, run against random stale
// proposals, some of which first make the change a person made. An accepted proposal must not have changed a target
// that a person changed, unless alike, and must keep every change of both sides. Two histories that end in the same
// document must give the same outcome.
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
  createTextBox,
  createTextRun,
  type Deck,
  deleteText,
  Editor,
  elementAssetIds,
  groupElements,
  insertText,
  moveBy,
  type Operation,
  resizeTableAxis,
  type SlideElement,
  surfaceAssetIds,
  type TextBody,
  ungroupElements,
} from "./index.ts";

function rng(seed: number) {
  return () => {
    seed = (seed * 1664525 + 1013904223) >>> 0;
    return seed / 2 ** 32;
  };
}

type Asset = Deck["assets"][number];
const text = (value: string) => createTextBody([createParagraph([createTextRun(value)])]);
const asset = (id: string, uri: string): Asset => ({ id, kind: "image", mimeType: "image/png", uri, pixelWidth: 10, pixelHeight: 10 });
const frame = (x: number, y: number) => createFrame(x, y, 100000, 100000);

function sampleDeck(): Deck {
  const deck = createEmptyDeck();
  deck.assets.push(asset("img", "memory:img"), asset("img2", "memory:img2"));
  const inner = createGroup("h", [createShape("c", "rect", frame(400000, 0), { text: text("Inner") })]);
  const s1 = createSlide("s1", [
    createGroup("g", [createShape("a", "rect", frame(0, 0)), createShape("b", "rect", frame(200000, 0), { text: text("Body") }), inner]),
    createShape("x", "rect", frame(0, 300000), { text: text("Title") }),
    createImage("y", "img", frame(0, 450000)),
    createShape("z", "rect", frame(200000, 450000)),
    createTextBox("t", createFrame(0, 600000, 500000, 100000), text("Hello world")),
  ]);
  s1.layout = {
    type: "rows",
    gap: 0,
    padding: 0,
    children: [
      { type: "element", elementId: "y" },
      { type: "element", elementId: "z" },
    ],
  };
  const s2 = createSlide("s2", [
    createShape("w", "ellipse", frame(0, 0)),
    createTable("tbl", createFrame(0, 200000, 400000, 200000), 2, 2),
  ]);
  const s3 = createSlide("s3", [createShape("v", "rect", frame(0, 0), { text: text("Second") })]);
  deck.slides.push(s1, s2, s3);
  return deck;
}

interface Located {
  element: SlideElement;
  slide: string;
  parent: string | null;
  index: number;
}

function elements(deck: Deck): Map<string, Located> {
  const map = new Map<string, Located>();
  const visit = (list: readonly SlideElement[], slide: string, parent: string | null) => {
    for (const [index, element] of list.entries()) {
      map.set(element.id, { element, slide, parent, index });
      if (element.type === "group") visit(element.children, slide, element.id);
    }
  };
  for (const slide of deck.slides) visit(slide.elements, slide.id, null);
  return map;
}

const plain = (body: TextBody) => body.paragraphs.map((p) => p.inlines.map((i) => (i.type === "text" ? i.text : "\n")).join("")).join("\n");

function textTargets(deck: Deck) {
  const out: { elementId: string; cellId?: string; length: number }[] = [];
  for (const { element } of elements(deck).values()) {
    if (element.type === "shape" && element.text && !element.pageNumber)
      out.push({ elementId: element.id, length: plain(element.text).length });
    if (element.type === "table")
      for (const cell of element.cells) out.push({ elementId: element.id, cellId: cell.id, length: plain(cell.text).length });
  }
  return out;
}

const kinds = [
  "rename",
  "describe",
  "moveBy",
  "insertText",
  "deleteText",
  "formatText",
  "delete",
  "insert",
  "move",
  "reorder",
  "group",
  "ungroup",
  "replace",
  "replaceSlide",
  "layout",
  "asset",
  "children",
  "axis",
  "paragraph",
  "anchor",
  "moveSlide",
] as const;

/** One random edit of the document as it is, or no operations when the kind does not apply. */
function randomEdit(deck: Deck, rand: () => number, prefix: string): Operation[] {
  const pick = <T>(xs: readonly T[]): T => xs[Math.floor(rand() * xs.length)]!;
  const all = [...elements(deck).values()];
  const top = all.filter((e) => e.parent === null);
  const groups = all.filter((e) => e.element.type === "group");
  const shapes = all.filter((e) => e.element.type === "shape");
  const id = () => `${prefix}${Math.floor(rand() * 1e9)}`;
  const range = (min: number) => {
    const targets = textTargets(deck).filter((t) => t.length >= min);
    if (!targets.length) return undefined;
    const target = pick(targets);
    const from = Math.floor(rand() * (target.length - min + 1));
    return { ...target, from };
  };
  switch (pick(kinds)) {
    case "rename":
      return [{ type: "setElementProps", elementId: pick(all).element.id, props: { name: id() } }];
    case "describe":
      return [{ type: "setElementProps", elementId: pick(all).element.id, props: { description: id() } }];
    case "moveBy":
      return top.length ? moveBy(deck, [pick(top).element.id], 1000 + Math.floor(rand() * 10000), 0) : [];
    case "insertText": {
      const at = range(0);
      return at ? insertText(deck, at.elementId, at.from, "z", at.cellId) : [];
    }
    case "deleteText": {
      const at = range(2);
      return at
        ? deleteText(deck, at.elementId, at.from, at.from + 1 + Math.floor(rand() * Math.min(3, at.length - at.from - 1)), at.cellId)
        : [];
    }
    case "formatText": {
      const at = range(2);
      if (!at) return [];
      const style = pick([{ bold: true }, { italic: true }]);
      return [
        { type: "formatText", elementId: at.elementId, ...(at.cellId ? { cellId: at.cellId } : {}), from: at.from, to: at.from + 1, style },
      ];
    }
    case "delete":
      return all.length > 3 ? [{ type: "deleteElement", elementId: pick(all).element.id }] : [];
    case "insert": {
      const parent = groups.length && rand() < 0.4 ? pick(groups) : undefined;
      const slideId = parent ? parent.slide : pick(deck.slides).id;
      const list = parent?.element.type === "group" ? parent.element.children : deck.slides.find((s) => s.id === slideId)!.elements;
      const element = createShape(id(), "rect", frame(0, 0));
      return [
        { type: "insertElement", slideId, parentId: parent?.element.id ?? null, index: Math.floor(rand() * (list.length + 1)), element },
      ];
    }
    case "move": {
      const slide = pick(deck.slides);
      const index = Math.floor(rand() * (slide.elements.length + 1));
      return [{ type: "moveElement", elementId: pick(all).element.id, slideId: slide.id, parentId: null, index }];
    }
    case "reorder": {
      const e = pick(all);
      const owner = e.parent ? elements(deck).get(e.parent)!.element : undefined;
      const siblings = owner?.type === "group" ? owner.children : deck.slides.find((s) => s.id === e.slide)!.elements;
      return [
        { type: "moveElement", elementId: e.element.id, slideId: e.slide, parentId: e.parent, index: Math.floor(rand() * siblings.length) },
      ];
    }
    case "group": {
      const slide = pick(deck.slides);
      if (slide.elements.length < 2) return [];
      const i = Math.floor(rand() * (slide.elements.length - 1));
      return groupElements(deck, [slide.elements[i]!.id, slide.elements[i + 1]!.id], id());
    }
    case "ungroup":
      return groups.length ? ungroupElements(deck, [pick(groups).element.id]) : [];
    case "replace": {
      // Delete an element and insert it again with the same ID, changed or not.
      const e = pick(all);
      const copy = structuredClone(e.element);
      if (rand() < 0.5) copy.name = id();
      if (copy.type === "shape" && copy.text && rand() < 0.5) copy.text = text(`Replaced ${id()}`);
      return [
        { type: "deleteElement", elementId: e.element.id },
        { type: "insertElement", slideId: e.slide, parentId: e.parent, index: e.index, element: copy },
      ];
    }
    case "replaceSlide": {
      const index = Math.floor(rand() * deck.slides.length);
      const slide = structuredClone(deck.slides[index]!);
      if (slide.elements.length && rand() < 0.5) slide.elements.splice(Math.floor(rand() * slide.elements.length), 1);
      return [
        { type: "deleteSlide", slideId: slide.id },
        { type: "insertSlide", index, slide },
      ];
    }
    case "layout": {
      const slide = deck.slides[0]!;
      const children =
        slide.layout && slide.layout.type !== "element" ? slide.layout.children : [{ type: "element" as const, elementId: "z" }];
      const layout = pick([null, { type: "rows" as const, gap: 0, padding: 10000 * Math.floor(1 + rand() * 3), children }]);
      return [{ type: "setSlideProps", slideId: slide.id, props: { layout } }];
    }
    case "asset": {
      const used = new Set(deck.slides.flatMap(surfaceAssetIds));
      const index = deck.assets.findIndex((a) => a.id === "img2");
      const choice = Math.floor(rand() * 3);
      if (choice === 0 && index >= 0)
        return [
          { type: "deleteAsset", assetId: "img2" },
          { type: "insertAsset", index, asset: asset("img2", `memory:${id()}`) },
        ];
      if (choice === 1 && index >= 0 && !used.has("img2")) return [{ type: "deleteAsset", assetId: "img2" }];
      if (!shapes.length || !deck.assets.length) return [];
      const fill = { kind: "image" as const, assetId: pick(deck.assets).id, crop: { left: 0, top: 0, right: 0, bottom: 0 } };
      return [{ type: "setElementProps", elementId: pick(shapes).element.id, props: { fill } }];
    }
    case "children": {
      const group = groups.length ? pick(groups).element : undefined;
      if (group?.type !== "group" || !group.children.length) return [];
      const children = structuredClone(group.children);
      const i = Math.floor(rand() * children.length);
      children[i] = { ...children[i]!, name: id() };
      return [{ type: "setElementProps", elementId: group.id, props: { children } }];
    }
    case "axis": {
      const table = all.find((e) => e.element.type === "table")?.element;
      if (table?.type !== "table") return [];
      const choice = Math.floor(rand() * 3);
      if (choice === 0) return changeTableAxis(deck, table.id, pick(["row", "column"] as const), 0, "insert");
      if (choice === 1 && table.rows.length > 1) return changeTableAxis(deck, table.id, "row", 0, "delete");
      return resizeTableAxis(deck, table.id, "row", 0, 90000 + Math.floor(rand() * 50000));
    }
    case "paragraph": {
      const targets = textTargets(deck).filter((t) => !t.cellId);
      const align = pick(["center", "right"] as const);
      return targets.length ? [{ type: "setParagraphProps", elementId: pick(targets).elementId, index: 0, props: { align } }] : [];
    }
    case "anchor": {
      const targets = textTargets(deck).filter((t) => !t.cellId);
      const anchor = pick(["bottom", "middle"] as const);
      return targets.length ? [{ type: "setTextBodyProps", elementId: pick(targets).elementId, props: { anchor } }] : [];
    }
    case "moveSlide":
      return [{ type: "moveSlide", slideId: pick(deck.slides).id, index: Math.floor(rand() * deck.slides.length) }];
  }
}

function apply(deck: Deck, operations: readonly Operation[]): Deck {
  return operations.reduce((next, op) => applyOperation(next, op).deck, deck);
}

/** Commits a random edit that the editor accepts, and returns it, or none. */
function validEdit(editor: Editor, rand: () => number, prefix: string): Operation[] {
  let operations: Operation[];
  try {
    operations = randomEdit(editor.deck, rand, prefix);
  } catch {
    return [];
  }
  return operations.length && editor.transact({ operations, origin: "user" }).ok ? operations : [];
}

/**
 * The values of an element, split finer where a value holds independent parts: the fields of a frame and the rows,
 * columns and cells of a table by ID. A table's width and height follow from its columns and rows. Its place is its
 * parent, or its slide at the top level, so a child goes with its group.
 */
function facets(element: SlideElement, deck: Deck, located: Located): Record<string, unknown> {
  const out: Record<string, unknown> = { place: located.parent ?? located.slide };
  for (const [key, value] of Object.entries(element)) {
    if (key === "children") continue;
    if (key === "frame") {
      for (const [field, v] of Object.entries(value as object))
        if (!(element.type === "table" && (field === "cx" || field === "cy"))) out[`frame.${field}`] = v;
    } else if (element.type === "table" && (key === "rows" || key === "columns")) {
      for (const item of value as { id: string }[]) out[`${key}:${item.id}`] = item;
    } else if (element.type === "table" && key === "cells") {
      for (const { text: body, ...cell } of element.cells) {
        out[`cell:${cell.id}`] = cell;
        out[`text:${cell.id}`] = body;
      }
    } else out[key] = value;
  }
  // The image an element shows is the value of the asset it refers to.
  if (element.type !== "group") out.assets = elementAssetIds(element).map((a) => deck.assets.find((x) => x.id === a) ?? null);
  return out;
}

/** Every value of a document by key: element facets, their existence, slide layouts and assets. */
function values(deck: Deck): Map<string, unknown> {
  const out = new Map<string, unknown>();
  for (const [id, located] of elements(deck)) {
    out.set(`${id}\0exists`, true);
    for (const [key, value] of Object.entries(facets(located.element, deck, located))) out.set(`${id}\0${key}`, value);
  }
  for (const slide of deck.slides) out.set(`${slide.id}\0layout`, slide.layout);
  for (const a of deck.assets) out.set(`asset:${a.id}\0value`, a);
  return out;
}

function changes(before: Map<string, unknown>, after: Map<string, unknown>): Set<string> {
  const keys = new Set<string>();
  for (const key of new Set([...before.keys(), ...after.keys()])) {
    // An element that one side lacks differs in its existence, not in each of its values.
    const id = key.split("\0")[0]!;
    if (
      !key.endsWith("\0exists") &&
      !id.startsWith("asset:") &&
      !key.endsWith("\0layout") &&
      (!before.has(`${id}\0exists`) || !after.has(`${id}\0exists`))
    )
      continue;
    if (!isDeepStrictEqual(before.get(key), after.get(key))) keys.add(key);
  }
  return keys;
}

function lists(deck: Deck): Map<string, string[]> {
  const out = new Map<string, string[]>([["", deck.slides.map((s) => s.id)]]);
  const visit = (owner: string, list: readonly SlideElement[]) => {
    out.set(
      owner,
      list.map((e) => e.id),
    );
    for (const e of list) if (e.type === "group") visit(e.id, e.children);
  };
  for (const slide of deck.slides) visit(slide.id, slide.elements);
  return out;
}

/** The members of each list that both orders have, in the order of the first. */
function sharedOrder(a: readonly string[], b: readonly string[]): string[] {
  const other = new Set(b);
  return a.filter((id) => other.has(id));
}

/** The length of a longest common subsequence. */
function common(x: readonly string[], y: readonly string[]): number {
  let row = new Array<number>(y.length + 1).fill(0);
  for (const a of x) {
    const next = [0];
    for (const [j, b] of y.entries()) next.push(a === b ? row[j]! + 1 : Math.max(row[j + 1]!, next[j]!));
    row = next;
  }
  return row[y.length]!;
}

/** The members that changed place between two orders of the same members: those that some longest common subsequence leaves out. */
function movedMembers(before: readonly string[], after: readonly string[]): string[] {
  const longest = common(before, after);
  const without = (list: readonly string[], id: string) => list.filter((member) => member !== id);
  return before.filter((id) => common(without(before, id), without(after, id)) === longest);
}

/** Adds a moved key for each slide or element that changed place among its siblings between two documents. */
function addMoves(keys: Set<string>, before: Deck, after: Deck): Set<string> {
  const after_ = lists(after);
  for (const [owner, list] of lists(before)) {
    const other = after_.get(owner);
    if (other) for (const id of movedMembers(sharedOrder(list, other), sharedOrder(other, list))) keys.add(`${id}\0moved`);
  }
  return keys;
}

/**
 * What an accepted proposal got wrong. An element, a slide and an asset are each one target, and moving an element or
 * a slide among its siblings changes it: when both sides changed one, they must have made every change alike. A value
 * that one side changed keeps that side's value. The order of a list is a target too: when both sides changed the
 * order of the members they all have, they must agree.
 */
function violations(base: Deck, current: Deck, proposed: Deck, merged: Deck): string[] {
  const [b, c, p, m] = [base, current, proposed, merged].map(values) as [Map<string, unknown>, ...Map<string, unknown>[]];
  const human = addMoves(changes(b, c!), base, current);
  const own = addMoves(changes(b, p!), base, proposed);
  const holder = (key: string) => key.split("\0")[0]!;
  const humanHolders = new Set([...human].map(holder));
  const ownHolders = new Set([...own].map(holder));
  const out: string[] = [];
  for (const key of new Set([...human, ...own])) {
    const name = key.replace("\0", ".");
    if (humanHolders.has(holder(key)) && ownHolders.has(holder(key)) && !isDeepStrictEqual(p!.get(key), c!.get(key)))
      out.push(`both changed ${holder(key)}, differently in ${name}`);
    const side = human.has(key) ? c! : p!;
    if (!isDeepStrictEqual(m!.get(key), side.get(key))) out.push(`lost ${name}`);
  }
  const [lb, lc, lp, lm] = [base, current, proposed, merged].map(lists);
  // A member that both changed must also have the same place among the siblings both sides have.
  for (const [owner, hl] of lc!) {
    const pl = lp!.get(owner);
    if (!pl) continue;
    for (const id of movedMembers(sharedOrder(hl, pl), sharedOrder(pl, hl)))
      if (humanHolders.has(id) && ownHolders.has(id))
        out.push(`both changed ${id}, differently in its place among ${owner || "the slides"}`);
  }
  for (const [owner, list] of lb!) {
    const [hl, pl, ml] = [lc!.get(owner), lp!.get(owner), lm!.get(owner)];
    if (!hl || !pl || !ml) continue;
    const humanOrder = !isDeepStrictEqual(sharedOrder(list, hl), sharedOrder(hl, list));
    const ownOrder = !isDeepStrictEqual(sharedOrder(list, pl), sharedOrder(pl, list));
    if (humanOrder && ownOrder && !isDeepStrictEqual(sharedOrder(sharedOrder(hl, pl), list), sharedOrder(sharedOrder(pl, hl), list)))
      out.push(`both changed the order of ${owner || "the slides"}`);
    const at = [list, hl, pl, ml].map((x) => new Map(x.map((id, i) => [id, i])));
    const ids = list.filter((id) => at.every((positions) => positions.has(id)));
    for (const [i, x] of ids.entries())
      for (const y of ids.slice(i + 1)) {
        const [ob, oc, op, om] = at.map((positions) => positions.get(x)! < positions.get(y)!);
        if (om !== (oc !== ob ? oc : op)) out.push(`lost the order of ${x} and ${y}`);
      }
  }
  return out;
}

type Step = Operation[] | "undo" | "redo";

/** Operations and the operations that undo them. */
function undone(deck: Deck, operations: Operation[]): Operation[][] {
  const inverse: Operation[][] = [];
  for (const op of operations) {
    const result = applyOperation(deck, op);
    inverse.unshift(result.inverse);
    deck = result.deck;
  }
  return [operations, inverse.flat()];
}

/**
 * Another history that ends in the same document: some moves and renames become replacements, with undone renames
 * and deletions of text. Deleting an element takes it out of a flow layout, so elements in one are not replaced.
 */
function rewrite(base: Deck, steps: readonly Operation[][], rand: () => number): Operation[][] {
  const out: Operation[][] = [];
  let deck = base;
  for (const operations of steps) {
    const [op] = operations;
    const choice = rand();
    const after = apply(deck, operations);
    const laidOut = (id: string) => deck.slides.some((slide) => JSON.stringify(slide.layout ?? null).includes(`"${id}"`));
    if (op && "elementId" in op && laidOut(op.elementId)) out.push(operations);
    else if (operations.length === 1 && op?.type === "moveElement" && choice < 0.4) {
      const element = elements(deck).get(op.elementId)!.element;
      out.push([
        { type: "deleteElement", elementId: op.elementId },
        { type: "insertElement", slideId: op.slideId, parentId: op.parentId, index: op.index, element },
      ]);
    } else if (
      operations.length === 1 &&
      op?.type === "setElementProps" &&
      ("name" in op.props || "description" in op.props) &&
      choice < 0.7
    ) {
      const { slide, parent, index } = elements(deck).get(op.elementId)!;
      const element = elements(after).get(op.elementId)!.element;
      out.push([
        { type: "deleteElement", elementId: op.elementId },
        { type: "insertElement", slideId: slide, parentId: parent, index, element },
      ]);
    } else {
      const all = [...elements(deck).values()];
      const texts = textTargets(deck).filter((target) => target.length);
      if (choice < 0.8 && all.length) {
        const rename: Operation = {
          type: "setElementProps",
          elementId: all[Math.floor(rand() * all.length)]!.element.id,
          props: { name: "Temporary" },
        };
        out.push(...undone(deck, [rename]));
      } else if (choice < 0.95 && texts.length) {
        const target = texts[Math.floor(rand() * texts.length)]!;
        const from = Math.floor(rand() * target.length);
        const to = from + 1 + Math.floor(rand() * (target.length - from));
        out.push(...undone(deck, deleteText(deck, target.elementId, from, to, target.cellId)));
      }
      out.push(operations);
    }
    deck = after;
  }
  return out;
}

function run(base: Deck, steps: readonly Step[], proposal: Operation[]) {
  const editor = new Editor(base);
  for (const step of steps) {
    if (step === "undo") expect(editor.undo()?.ok).toBe(true);
    else if (step === "redo") expect(editor.redo()?.ok).toBe(true);
    else expect(editor.transact({ operations: step, origin: "user" }).ok).toBe(true);
  }
  const current = editor.deck;
  const pending = editor.propose({ baseVersion: 0, operations: proposal });
  expect(pending.errors).toEqual([]);
  const accepted = editor.accept(pending).ok;
  if (!accepted) expect(editor.deck).toBe(current);
  return { current, accepted, merged: editor.deck };
}

describe("rebasing judges values, not operations", () => {
  it.each(Array.from({ length: 24 }, (_, i) => i + 1))("on random histories and proposals (seed %i)", (seed) => {
    const rand = rng(seed);
    let accepted = 0;
    let conflicted = 0;
    for (let trial = 0; trial < 25; trial++) {
      const base = sampleDeck();
      const probe = new Editor(base);
      // The operations that each step committed, so that undo and redo can be written out as edits.
      let committed: Operation[] = [];
      probe.subscribe((event) => {
        committed = [...event.operations];
      });
      const steps: Step[] = [];
      const history: Operation[][] = [];
      for (let i = 0, n = 1 + Math.floor(rand() * 3); i < n; i++) {
        const r = rand();
        const step =
          r < 0.15 && probe.undo()?.ok
            ? "undo"
            : r >= 0.15 && r < 0.2 && probe.redo()?.ok
              ? "redo"
              : r >= 0.2
                ? validEdit(probe, rand, "h")
                : [];
        if (step.length) steps.push(step);
        // A step that changes nothing commits nothing.
        if (step.length && committed.length) history.push(committed);
        committed = [];
      }
      // A proposal that starts with the first change a person made agrees with it halfway, then edits on.
      const author = new Editor(base);
      const proposal: Operation[] = [];
      const first = steps[0];
      if (typeof first === "object" && rand() < 0.3 && author.transact({ operations: first, origin: "user" }).ok) proposal.push(...first);
      for (let i = 0, n = 1 + Math.floor(rand() * 2); i < n; i++) proposal.push(...validEdit(author, rand, "p"));
      const proposed = author.deck;
      if (!proposal.length || !steps.length) continue;
      const result = run(base, steps, proposal);
      if (result.accepted) {
        accepted++;
        expect(violations(base, result.current, proposed, result.merged), `trial ${trial}`).toEqual([]);
      } else conflicted++;
      const other = run(base, rewrite(base, history, rand), proposal);
      expect(other.current).toEqual(result.current);
      expect({ accepted: other.accepted, merged: other.merged }, `trial ${trial}`).toEqual({
        accepted: result.accepted,
        merged: result.merged,
      });
    }
    expect(accepted).toBeGreaterThan(0);
    expect(conflicted).toBeGreaterThan(0);
  });
});
