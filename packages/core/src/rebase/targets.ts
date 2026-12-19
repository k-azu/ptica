import { elementAssetIds, fillAssetIds, surfaceAssetIds } from "../asset-references.ts";
import type { Deck, FlowLayout, MasterLayout, Section, Slide, SlideElement, SlideMaster } from "../drawing-view.ts";
import { elementReferences, forEachHeldId, ownedIds } from "../element-traits.ts";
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
 *
 * layout:ID and master:ID hold a master layout and a slide master, so that a target can depend on one. They change
 * with the setting of the deck that lists them, deck:masterLayouts or deck:masters, which a conflict names instead.
 */
export type Target = `${TargetKind}:${string}`;
type TargetKind = "element" | "slide" | "deck" | "asset" | "section" | "order" | "layout" | "master";

/** What holds a target that is not an order. A deck holder holds the value of its setting. */
type Holder =
  | { kind: "element"; value: SlideElement; owner: string }
  | { kind: "slide"; value: Slide }
  | { kind: "deck"; value: unknown }
  | { kind: "asset"; value: ImageAsset }
  | { kind: "section"; value: Section }
  | { kind: "layout"; value: MasterLayout }
  | { kind: "master"; value: SlideMaster };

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
    if (name !== "slides" && name !== "assets" && name !== "sections") holders.set(`deck:${name}`, { kind: "deck", value });
  for (const asset of deck.assets) {
    const target: Target = `asset:${asset.id}`;
    claim(asset.id, target);
    holders.set(target, { kind: "asset", value: asset });
  }
  for (const section of deck.sections ?? []) {
    const target: Target = `section:${section.id}`;
    claim(section.id, target);
    holders.set(target, { kind: "section", value: section });
  }
  for (const master of deck.masters ?? []) {
    holders.set(`master:${master.id}`, { kind: "master", value: master });
    claim(master.id, "deck:masters");
    for (const element of master.elements) for (const id of ownedIds(element)) claim(id, "deck:masters");
  }
  for (const layout of deck.masterLayouts ?? []) {
    holders.set(`layout:${layout.id}`, { kind: "layout", value: layout });
    claim(layout.id, "deck:masterLayouts");
    for (const element of layout.elements) for (const id of ownedIds(element)) claim(id, "deck:masterLayouts");
  }
  const visit = (list: readonly SlideElement[], owner: string) => {
    orders.set(
      `order:${owner}`,
      list.map((element) => element.id),
    );
    for (const element of list) {
      const target: Target = `element:${element.id}`;
      forEachHeldId(element, (id) => claim(id, target));
      holders.set(target, { kind: "element", value: element, owner });
      if (element.type === "group") visit(element.children, element.id);
    }
  };
  for (const slide of deck.slides) {
    const target: Target = `slide:${slide.id}`;
    claim(slide.id, target);
    holders.set(target, { kind: "slide", value: slide });
    visit(slide.elements, slide.id);
  }
  return {
    deck,
    holders,
    orders,
    assets: new Map(deck.assets.map((asset) => [asset.id, asset])),
    duplicates,
  };
}

/** The value of a target that is not an order, or undefined when the document lacks it. */
function value(at: Index, target: Target): unknown {
  const holder = at.holders.get(target);
  if (!holder) return undefined;
  const images = (ids: readonly string[]) => ids.map((id) => at.assets.get(id) ?? null);
  switch (holder.kind) {
    case "element": {
      const element = holder.value;
      const own = element.type === "group" ? { ...element, children: undefined } : element;
      return { element: own, place: holder.owner, images: element.type === "group" ? [] : images(elementAssetIds(element)) };
    }
    case "slide":
      return { slide: { ...holder.value, elements: undefined }, images: images(fillAssetIds(holder.value.background)) };
    case "deck": {
      const listed = surfaces(at.deck, target);
      return listed ? { value: holder.value, images: images(listed.flatMap(surfaceAssetIds)) } : { value: holder.value };
    }
    default:
      return holder.value;
  }
}

const owner = (holder: Holder | undefined) => (holder?.kind === "element" ? holder.owner : undefined);

/** The slide masters or the master layouts, for the setting of the deck that lists them. */
function surfaces(deck: Deck, target: Target): readonly (SlideMaster | MasterLayout)[] | undefined {
  if (target === "deck:masters") return deck.masters ?? [];
  if (target === "deck:masterLayouts") return deck.masterLayouts ?? [];
  return undefined;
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
  if (x?.value === y?.value && owner(x) === owner(y) && a.deck.assets === b.deck.assets) return true;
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
  const targets = new Set<Target>();
  for (const at of [before, after])
    for (const [target, holder] of at.holders) if (holder.kind !== "layout" && holder.kind !== "master") targets.add(target);
  for (const at of [before, after]) for (const target of at.orders.keys()) targets.add(target);
  const out = new Set<Target>();
  for (const target of targets) if (!same(target, before, after)) out.add(target);
  for (const target of [...out].filter((target) => target.startsWith("order:"))) {
    const [x, y] = shared(target, before, after);
    for (const id of moved(x!, y!)) out.add(target === "order:" ? `slide:${id}` : `element:${id}`);
  }
  return out;
}

/** Whether a target changed between two documents, counting a slide or an element that changed place. */
export function differs(target: Target, a: Index, b: Index): boolean {
  if (!same(target, a, b)) return true;
  const holder = a.holders.get(target);
  if (holder?.kind !== "slide" && holder?.kind !== "element") return false;
  const order: Target = holder.kind === "slide" ? "order:" : `order:${holder.owner}`;
  if (same(order, a, b)) return false;
  const [x, y] = shared(order, a, b);
  return moved(x!, y!).includes(holder.value.id);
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
 * The targets that one depends on: its owner, assets, the elements it references (elementReferences), flow-layout
 * elements, master layouts and slide masters, and assets used by masters or master layouts.
 */
export function dependencies(target: Target, at: Index): Target[] {
  const holder = at.holders.get(target);
  switch (holder?.kind) {
    case "element": {
      const element = holder.value;
      const deps: Target[] = [at.holders.has(`element:${holder.owner}`) ? `element:${holder.owner}` : `slide:${holder.owner}`];
      if (element.type !== "group") for (const id of elementAssetIds(element)) deps.push(`asset:${id}`);
      for (const reference of elementReferences(element)) deps.push(`element:${reference.id}`);
      return deps;
    }
    case "slide": {
      const slide = holder.value;
      const deps = fillAssetIds(slide.background).map((id): Target => `asset:${id}`);
      if (slide.layout) for (const id of flowLayoutElementIds(slide.layout)) deps.push(`element:${id}`);
      if (slide.masterLayoutId) deps.push(`layout:${slide.masterLayoutId}`);
      return deps;
    }
    case "deck": {
      const deps = (surfaces(at.deck, target) ?? []).flatMap(surfaceAssetIds).map((id): Target => `asset:${id}`);
      if (target === "deck:masterLayouts")
        for (const id of new Set((at.deck.masterLayouts ?? []).map((layout) => layout.masterId))) deps.push(`master:${id}`);
      if (target === "deck:defaultMasterLayoutId" && at.deck.defaultMasterLayoutId) deps.push(`layout:${at.deck.defaultMasterLayoutId}`);
      return deps;
    }
    default:
      return [];
  }
}

/** The target that a conflict names: a master layout or a slide master changes with the setting that lists it. */
export function named(target: Target): Target {
  const { kind } = parse(target);
  return kind === "layout" ? "deck:masterLayouts" : kind === "master" ? "deck:masters" : target;
}

/** The ID in a target's key, and its kind. */
export function parse(target: Target): { kind: TargetKind; id: string } {
  const split = target.indexOf(":");
  return { kind: target.slice(0, split) as TargetKind, id: target.slice(split + 1) };
}

/** Describes a target for a person, with an element's name when it has one. */
export function describe(target: Target, at: Index): string {
  const { kind, id } = parse(target);
  switch (kind) {
    case "order":
      return id ? `the order of the elements in ${id}` : "the order of the slides";
    case "deck":
      return `the deck's ${id}`;
    case "element": {
      const holder = at.holders.get(target);
      const name = holder?.kind === "element" ? holder.value.name : undefined;
      return `element ${id}${name ? ` (${name})` : ""}`;
    }
    case "layout":
      return `master layout ${id}`;
    case "master":
      return `slide master ${id}`;
    default:
      return `${kind} ${id}`;
  }
}
