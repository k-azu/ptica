import { elementAssetIds, fillAssetIds } from "../asset-references.ts";
import type { Deck, Slide, SlideElement } from "../drawing-view.ts";
import type { ImageAsset } from "../schema.ts";
import { sameJson } from "../snapshot.ts";

/** What holds values: the deck, a slide, an element, an asset or a section, with the group or slide that holds it. */
interface Holder {
  value: object;
  owner?: string;
}

/** The values of a holder by name. Its existence is the value named exists. */
type Values = Map<string, unknown>;

const isText = (name: string) => name === "text" || name.startsWith("text:");

function holders(deck: Deck) {
  const out = new Map<string, Holder>([["deck", { value: deck }]]);
  for (const asset of deck.assets) out.set(`asset:${asset.id}`, { value: asset });
  for (const section of deck.sections ?? []) out.set(`section:${section.id}`, { value: section });
  const visit = (list: readonly SlideElement[], owner: string) => {
    for (const element of list) {
      out.set(element.id, { value: element, owner });
      if (element.type === "group") visit(element.children, element.id);
    }
  };
  for (const slide of deck.slides) {
    out.set(slide.id, { value: slide });
    visit(slide.elements, slide.id);
  }
  return out;
}

/** The values of a holder, split finer where a value holds independent parts. */
function values(id: string, holder: Holder | undefined, assets: ReadonlyMap<string, ImageAsset>): Values | undefined {
  if (!holder) return undefined;
  const out: Values = new Map();
  const images = (ids: readonly string[]) =>
    out.set(
      "images",
      ids.map((asset) => assets.get(asset) ?? null),
    );
  // A row, a column and a cell hold independent values, such as a size and metadata.
  const fields = (prefix: string, item: object) => {
    for (const [field, value] of Object.entries(item)) if (field !== "id") out.set(`${prefix}.${field}`, value);
  };
  if (id === "deck") {
    for (const [name, value] of Object.entries(holder.value))
      if (name !== "slides" && name !== "assets" && name !== "sections") out.set(name, value);
    return out;
  }
  out.set("exists", id.startsWith("asset:") || id.startsWith("section:") ? holder.value : true);
  if (holder.owner === undefined && "elements" in holder.value) {
    const slide = holder.value as Slide;
    for (const [name, value] of Object.entries(slide)) if (name !== "id" && name !== "elements") out.set(name, value);
    images(fillAssetIds(slide.background));
    return out;
  }
  if (holder.owner === undefined) return out;
  const element = holder.value as SlideElement;
  out.set("place", holder.owner);
  // What an image shows is the value of the asset it refers to, which a change of the asset or of the reference sets.
  if (element.type !== "group") images(elementAssetIds(element));
  for (const [name, value] of Object.entries(element)) {
    if (name === "id" || name === "children") continue;
    if (name === "frame") {
      // The size of a table follows its rows and columns.
      for (const [field, v] of Object.entries(value as object))
        if (!(element.type === "table" && (field === "cx" || field === "cy"))) out.set(`frame.${field}`, v);
    } else if (element.type === "table" && (name === "rows" || name === "columns")) {
      out.set(
        `${name}.order`,
        element[name].map((item) => item.id),
      );
      for (const item of element[name]) fields(`${name}:${item.id}`, item);
    } else if (element.type === "table" && name === "cells") {
      for (const { text, ...cell } of element.cells) {
        fields(`cell:${cell.id}`, cell);
        out.set(`text:${cell.id}`, text);
      }
    } else if (element.type === "custom" && name === "textSlots") {
      for (const [slot, text] of Object.entries(element.textSlots ?? {})) out.set(`text:slot:${slot}`, text);
    } else out.set(name, value);
  }
  return out;
}

/** The names of the values that differ. A holder that one side lacks differs only in its existence. */
function changed(before: Values | undefined, after: Values | undefined): Set<string> {
  if (!before || !after) return new Set(before || after ? ["exists"] : []);
  const out = new Set<string>();
  for (const name of new Set([...before.keys(), ...after.keys()])) if (!sameJson(before.get(name), after.get(name))) out.add(name);
  return out;
}

/**
 * Checks every value of the merged document: it has the latest value where only a person changed it, the proposal's
 * value where only the proposal changed it, and the value both agree on where both changed it. Text that both
 * changed is left to the transform of its ranges. The checks of each operation compare documents halfway through the
 * proposal, where an earlier operation can make the two versions agree, so this check of the final documents keeps a
 * proposal from undoing a concurrent change in any order of operations.
 *
 * A person who moved an element out of what the proposal deletes keeps it, with what is inside it.
 *
 * Returns the ID and name of the first value that the merge would get wrong, or undefined.
 */
export function lostValue(base: Deck, latest: Deck, proposed: Deck, merged: Deck): { id: string; name: string } | undefined {
  const decks = [base, latest, proposed, merged];
  const [b, l, p, m] = decks.map(holders) as [Map<string, Holder>, Map<string, Holder>, Map<string, Holder>, Map<string, Holder>];
  // The documents share what did not change, so a holder that is the same object in the same place in two of them has
  // the same values there, unless an asset changed and with it what the holder shows.
  const assetsChanged = decks.some((deck) => deck.assets !== base.assets);
  const assets = decks.map((deck) => new Map(deck.assets.map((asset) => [asset.id, asset])));
  const moved = (id: string) => {
    const [from, to, result] = [b.get(id)?.owner, l.get(id)?.owner, m.get(id)?.owner];
    return from !== undefined && to !== undefined && from !== to && result === to;
  };
  const same = (x: Holder | undefined, y: Holder | undefined) => !assetsChanged && x?.value === y?.value && x?.owner === y?.owner;
  for (const id of new Set([...b.keys(), ...l.keys(), ...p.keys(), ...m.keys()])) {
    const at = [b.get(id), l.get(id), p.get(id), m.get(id)];
    // What only one side changed, or nobody, and the merge has as that side made it, is right.
    if ((same(at[0], at[2]) && same(at[1], at[3])) || (same(at[0], at[1]) && same(at[2], at[3]))) continue;
    const [vb, vl, vp, vm] = at.map((holder, i) => values(id, holder, assets[i]!));
    const human = changed(vb, vl);
    const own = changed(vb, vp);
    // An element that the proposal deletes and the merge keeps was moved out of what the proposal deletes.
    const kept = () => {
      if (vp || !vm) return false;
      for (let holder: string | undefined = id; holder; holder = l.get(holder)?.owner) if (moved(holder)) return true;
      return false;
    };
    for (const name of new Set([...human, ...own])) {
      const [value, proposal, result] = [vl?.get(name), vp?.get(name), vm?.get(name)];
      const ok = !own.has(name)
        ? sameJson(result, value)
        : !human.has(name)
          ? sameJson(result, proposal) || kept()
          : isText(name) || (sameJson(proposal, value) && sameJson(result, value));
      if (!ok) return { id, name };
    }
  }
  return undefined;
}
