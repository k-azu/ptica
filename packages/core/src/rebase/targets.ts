import { elementAssetIds, fillAssetIds, surfaceAssetIds } from "../asset-references.ts";
import type { Deck, FlowLayout, Slide, SlideElement } from "../drawing-view.ts";
import { ownedIds } from "../element-traits.ts";
import type { ImageAsset } from "../schema.ts";
import { sameJson } from "../snapshot.ts";

/**
 * A target, the unit that a conflict names. Its key is its kind and ID:
 * - element:ID, an element with everything in it except the children of a group, its place (the group or slide that
 *   holds it) and the images it shows;
 * - slide:ID, a slide's own properties, without its elements, with the image of its background;
 * - deck:NAME, one setting of the deck;
 * - asset:ID and section:ID;
 * - order:ID, the order of the slides (order:) or of the children of a slide or group. It changes only when two
 *   members that both versions have change places, so adding or removing a member does not change it.
 * A slide or an element that changes place among its siblings changes too, as moved() decides.
 */
export type Target = string;

interface Holder {
  value: object;
  owner?: string;
}

export interface DuplicateId {
  id: string;
  first: Target;
  second: Target;
}

/** What holds each target in one document. The values are read only for the targets that need comparing. */
export interface Index {
  deck: Deck;
  holders: Map<Target, Holder>;
  /** The member IDs of each order target. */
  orders: Map<Target, string[]>;
  assets: Map<string, ImageAsset>;
  masterIds: Set<string>;
  masterLayoutIds: Set<string>;
  /** IDs that appear more than once across the document, including across entity kinds. */
  duplicates: DuplicateId[];
}

export function index(deck: Deck): Index {
  const holders = new Map<Target, Holder>();
  const seenIds = new Map<string, Target>();
  const duplicates: DuplicateId[] = [];
  const claim = (id: string, target: Target) => {
    const first = seenIds.get(id);
    if (first !== undefined) duplicates.push({ id, first, second: target });
    else seenIds.set(id, target);
  };
  const orders = new Map<Target, string[]>([["order:", deck.slides.map((slide) => slide.id)]]);
  for (const [name, value] of Object.entries(deck))
    if (name !== "slides" && name !== "assets" && name !== "sections") holders.set(`deck:${name}`, { value: { value } });
  for (const asset of deck.assets) {
    const target = `asset:${asset.id}`;
    claim(asset.id, target);
    holders.set(target, { value: asset });
  }
  for (const section of deck.sections ?? []) {
    const target = `section:${section.id}`;
    claim(section.id, target);
    holders.set(target, { value: section });
  }
  const masterIds = new Set<string>();
  for (const master of deck.masters ?? []) {
    masterIds.add(master.id);
    claim(master.id, "deck:masters");
    for (const element of master.elements) for (const id of ownedIds(element)) claim(id, "deck:masters");
  }
  const masterLayoutIds = new Set<string>();
  for (const layout of deck.masterLayouts ?? []) {
    masterLayoutIds.add(layout.id);
    claim(layout.id, "deck:masterLayouts");
    for (const element of layout.elements) for (const id of ownedIds(element)) claim(id, "deck:masterLayouts");
  }
  const visit = (list: readonly SlideElement[], owner: string) => {
    orders.set(
      `order:${owner}`,
      list.map((element) => element.id),
    );
    for (const element of list) {
      const target = `element:${element.id}`;
      claim(element.id, target);
      holders.set(target, { value: element, owner });
      if (element.type === "table")
        for (const items of [element.rows, element.columns, element.cells]) for (const item of items) claim(item.id, target);
      if (element.type === "group") visit(element.children, element.id);
    }
  };
  for (const slide of deck.slides) {
    const target = `slide:${slide.id}`;
    claim(slide.id, target);
    holders.set(target, { value: slide });
    visit(slide.elements, slide.id);
  }
  return {
    deck,
    holders,
    orders,
    assets: new Map(deck.assets.map((asset) => [asset.id, asset])),
    masterIds,
    masterLayoutIds,
    duplicates,
  };
}

/** The value of a target that is not an order, or undefined when the document lacks it. */
function value(at: Index, target: Target): unknown {
  const holder = at.holders.get(target);
  if (!holder) return undefined;
  const images = (ids: readonly string[]) => ids.map((id) => at.assets.get(id) ?? null);
  if (target.startsWith("element:")) {
    const element = holder.value as SlideElement;
    const own = element.type === "group" ? { ...element, children: undefined } : element;
    return { element: own, place: holder.owner, images: element.type === "group" ? [] : images(elementAssetIds(element)) };
  }
  if (target.startsWith("slide:")) {
    const slide = holder.value as Slide;
    return { slide: { ...slide, elements: undefined }, images: images(fillAssetIds(slide.background)) };
  }
  if (target === "deck:masters") {
    return { value: at.deck.masters, images: images((at.deck.masters ?? []).flatMap(surfaceAssetIds)) };
  }
  if (target === "deck:masterLayouts") {
    return { value: at.deck.masterLayouts, images: images((at.deck.masterLayouts ?? []).flatMap(surfaceAssetIds)) };
  }
  return holder.value;
}

/** The members of an order target that all the documents have, in the order of the first. */
function shared(target: Target, ...at: Index[]): string[][] {
  const lists = at.map((x) => x.orders.get(target) ?? []);
  const sets = lists.map((list) => new Set(list));
  const common = new Set(lists[0]!.filter((id) => sets.every((set) => set.has(id))));
  return lists.map((list) => list.filter((id) => common.has(id)));
}

/** Whether two documents have the same value of a target. Members of an order compare by their relative order. */
export function same(target: Target, a: Index, b: Index): boolean {
  if (target.startsWith("order:")) {
    const [x, y] = shared(target, a, b);
    return sameJson(x, y);
  }
  const [x, y] = [a.holders.get(target), b.holders.get(target)];
  // The documents share what did not change, so the same object in the same place has the same value, unless an
  // asset that it shows changed.
  if (x?.value === y?.value && x?.owner === y?.owner && a.deck.assets === b.deck.assets) return true;
  return sameJson(value(a, target), value(b, target));
}

/**
 * The members that changed place between two orders of the same members: those outside a longest sequence that keeps
 * its order. Of two members that swap places, both moved.
 */
export function moved(before: readonly string[], after: readonly string[]): string[] {
  const at = new Map(before.map((id, i) => [id, i]));
  const positions = after.map((id) => at.get(id)!);
  const n = positions.length;
  // The longest increasing runs of positions that end and that start at each member (O(n log n) patience sort).
  const ending = new Array<number>(n);
  const starting = new Array<number>(n);
  const tails: number[] = [];
  for (let i = 0; i < n; i++) {
    const x = positions[i]!;
    let lo = 0;
    let hi = tails.length;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (tails[mid]! < x) lo = mid + 1;
      else hi = mid;
    }
    tails[lo] = x;
    ending[i] = lo + 1;
  }
  const longest = tails.length;
  tails.length = 0;
  for (let i = n - 1; i >= 0; i--) {
    const x = -positions[i]!;
    let lo = 0;
    let hi = tails.length;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (tails[mid]! < x) lo = mid + 1;
      else hi = mid;
    }
    tails[lo] = x;
    starting[i] = lo + 1;
  }
  // A member stays in place when every longest run holds it: it is in one, and no other member of one takes its rank.
  const ranks = new Map<number, number>();
  for (let i = 0; i < n; i++) if (ending[i]! + starting[i]! - 1 === longest) ranks.set(ending[i]!, (ranks.get(ending[i]!) ?? 0) + 1);
  return after.filter((_, i) => ending[i]! + starting[i]! - 1 !== longest || ranks.get(ending[i]!)! > 1);
}

/** The targets whose values differ between two documents, with the slides and elements that changed place. */
export function changed(before: Index, after: Index): Set<Target> {
  const out = new Set<Target>();
  for (const target of new Set([...before.holders.keys(), ...after.holders.keys(), ...before.orders.keys(), ...after.orders.keys()]))
    if (!same(target, before, after)) out.add(target);
  for (const target of [...out].filter((target) => target.startsWith("order:"))) {
    const [x, y] = shared(target, before, after);
    for (const id of moved(x!, y!)) out.add(target === "order:" ? `slide:${id}` : `element:${id}`);
  }
  return out;
}

/** Whether a target changed between two documents, counting a slide or an element that changed place. */
export function differs(target: Target, a: Index, b: Index): boolean {
  if (!same(target, a, b)) return true;
  const { kind, id } = parse(target);
  if (kind !== "slide" && kind !== "element") return false;
  const order = kind === "slide" ? "order:" : `order:${a.holders.get(target)?.owner}`;
  if (same(order, a, b)) return false;
  const [x, y] = shared(order, a, b);
  return moved(x!, y!).includes(id);
}

function flowLayoutElementIds(node: FlowLayout): string[] {
  const ids: string[] = [];
  const visit = (current: FlowLayout) => {
    if (current.type === "element") ids.push(current.elementId);
    else for (const child of current.children) visit(child);
  };
  visit(node);
  return ids;
}

/**
 * The holder targets that one depends on: owner, assets, connector/attachment targets, custom element references,
 * bound group children, flow-layout elements, and assets used by masters or master layouts.
 */
export function dependencies(target: Target, at: Index): Target[] {
  const holder = at.holders.get(target);
  if (!holder) return [];
  if (target.startsWith("element:")) {
    const element = holder.value as SlideElement;
    const owner = at.holders.has(`element:${holder.owner}`) ? `element:${holder.owner}` : `slide:${holder.owner}`;
    const deps: Target[] = [owner];
    if (element.type !== "group") for (const id of elementAssetIds(element)) deps.push(`asset:${id}`);
    if (element.type === "shape") {
      if (element.connections?.start) deps.push(`element:${element.connections.start.elementId}`);
      if (element.connections?.end) deps.push(`element:${element.connections.end.elementId}`);
      if (element.attachedTo) deps.push(`element:${element.attachedTo.elementId}`);
    } else if (element.type === "custom") {
      for (const id of Object.values(element.references.elements)) deps.push(`element:${id}`);
    } else if (element.type === "group" && element.binding) {
      for (const id of Object.values(element.binding.elements)) deps.push(`element:${id}`);
    }
    return deps;
  }
  if (target.startsWith("slide:")) {
    const slide = holder.value as Slide;
    const deps = fillAssetIds(slide.background).map((id) => `asset:${id}`);
    if (slide.layout) for (const id of flowLayoutElementIds(slide.layout)) deps.push(`element:${id}`);
    return deps;
  }
  if (target === "deck:masters") return (at.deck.masters ?? []).flatMap(surfaceAssetIds).map((id) => `asset:${id}`);
  if (target === "deck:masterLayouts") return (at.deck.masterLayouts ?? []).flatMap(surfaceAssetIds).map((id) => `asset:${id}`);
  return [];
}

/** Master layout IDs referenced by a target (a slide's masterLayoutId or the deck's defaultMasterLayoutId). */
export function layoutDependencies(target: Target, at: Index): string[] {
  const holder = at.holders.get(target);
  if (!holder) return [];
  if (target.startsWith("slide:")) {
    const layoutId = (holder.value as Slide).masterLayoutId;
    return layoutId ? [layoutId] : [];
  }
  if (target === "deck:defaultMasterLayoutId") return at.deck.defaultMasterLayoutId ? [at.deck.defaultMasterLayoutId] : [];
  return [];
}

/** Master IDs referenced by a target (masterLayouts referencing their parent masters). */
export function masterDependencies(target: Target, at: Index): string[] {
  if (target !== "deck:masterLayouts") return [];
  return [...new Set((at.deck.masterLayouts ?? []).map((layout) => layout.masterId))];
}

/** The ID in a target's key, and its kind. */
export function parse(target: Target): { kind: string; id: string } {
  const split = target.indexOf(":");
  return { kind: target.slice(0, split), id: target.slice(split + 1) };
}

/** Describes a target for a person, with an element's name when it has one. */
export function describe(target: Target, at: Index): string {
  const { kind, id } = parse(target);
  if (kind === "order") return id ? `the order of the elements in ${id}` : "the order of the slides";
  if (kind === "deck") return `the deck's ${id}`;
  if (kind === "element") {
    const name = (at.holders.get(target)?.value as SlideElement | undefined)?.name;
    return `element ${id}${name ? ` (${name})` : ""}`;
  }
  return `${kind} ${id}`;
}
