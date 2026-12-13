import { elementAssetIds, fillAssetIds } from "../asset-references.ts";
import type { Deck, Slide, SlideElement } from "../drawing-view.ts";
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
 */
export type Target = string;

interface Holder {
  value: object;
  owner?: string;
}

/** What holds each target in one document. The values are read only for the targets that need comparing. */
export interface Index {
  deck: Deck;
  holders: Map<Target, Holder>;
  /** The member IDs of each order target. */
  orders: Map<Target, string[]>;
  assets: Map<string, ImageAsset>;
  /** IDs that more than one slide or element has. */
  duplicates: string[];
}

export function index(deck: Deck): Index {
  const holders = new Map<Target, Holder>();
  const duplicates: string[] = [];
  const hold = (target: Target, holder: Holder) => {
    if (holders.has(target)) duplicates.push(parse(target).id);
    holders.set(target, holder);
  };
  const orders = new Map<Target, string[]>([["order:", deck.slides.map((slide) => slide.id)]]);
  for (const [name, value] of Object.entries(deck))
    if (name !== "slides" && name !== "assets" && name !== "sections") holders.set(`deck:${name}`, { value: { value } });
  for (const asset of deck.assets) holders.set(`asset:${asset.id}`, { value: asset });
  for (const section of deck.sections ?? []) holders.set(`section:${section.id}`, { value: section });
  const visit = (list: readonly SlideElement[], owner: string) => {
    orders.set(
      `order:${owner}`,
      list.map((element) => element.id),
    );
    for (const element of list) {
      hold(`element:${element.id}`, { value: element, owner });
      if (element.type === "group") visit(element.children, element.id);
    }
  };
  for (const slide of deck.slides) {
    hold(`slide:${slide.id}`, { value: slide });
    visit(slide.elements, slide.id);
  }
  return { deck, holders, orders, assets: new Map(deck.assets.map((asset) => [asset.id, asset])), duplicates };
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

/** Whether two documents changed the order of a target alike from a third: the members all three have. */
export function sameOrder(target: Target, base: Index, a: Index, b: Index): boolean {
  const [, x, y] = shared(target, base, a, b);
  return sameJson(x, y);
}

/** The targets whose values differ between two documents. */
export function changed(before: Index, after: Index): Set<Target> {
  const out = new Set<Target>();
  for (const target of new Set([...before.holders.keys(), ...after.holders.keys(), ...before.orders.keys(), ...after.orders.keys()]))
    if (!same(target, before, after)) out.add(target);
  return out;
}

/**
 * The targets that one changes in: the group or slide that holds an element and the assets it shows, and the assets
 * of a slide's background.
 */
export function dependencies(target: Target, at: Index): Target[] {
  const holder = at.holders.get(target);
  if (!holder) return [];
  if (target.startsWith("element:")) {
    const element = holder.value as SlideElement;
    const owner = at.holders.has(`element:${holder.owner}`) ? `element:${holder.owner}` : `slide:${holder.owner}`;
    return [owner, ...(element.type === "group" ? [] : elementAssetIds(element).map((id) => `asset:${id}`))];
  }
  if (target.startsWith("slide:")) return fillAssetIds((holder.value as Slide).background).map((id) => `asset:${id}`);
  return [];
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
