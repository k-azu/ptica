// Slides of one document in another one: with their own masters, or in the design that they find there.
import { OperationError } from "./apply.ts";
import { mapElementAssets, mapFillAssets } from "./asset-references.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck, ImageAsset, MasterLayout, SlideElement, SlideMaster } from "./drawing-view.ts";
import { copier } from "./element-copy.ts";
import { mapElementReferences, mapElements } from "./element-traits.ts";
import { fitDocument } from "./fit-document.ts";
import { mapFlowLayout } from "./flow-layout.ts";
import { linkCopies, mapSlideLinks } from "./links.ts";
import { layoutContent, moveToLayout } from "./masters.ts";
import { copyJson, sameJson } from "./snapshot.ts";
import { resolveThemeReferences } from "./theme.ts";

/** `source` brings the masters of the slides along, and `document` gives the slides the design of those beside them. */
export type SlideLook = "source" | "document";
/** How slides of another size go on those of the document: whole, or up to the edges, past which some of them can be. */
export type SlideFit = "contain" | "cover";

export interface SlideImportOptions {
  readonly index: number;
  /** The slides get the IDs `${prefix}s0`, `${prefix}s1` and so on, and an image has the same one with every look. */
  readonly prefix: string;
  readonly look: SlideLook;
  readonly fit: SlideFit;
  /** Whether an image of the source has the same bytes as one of the document. */
  sameImage(sourceId: string, id: string): boolean;
  /**
   * The slides are of this document. Their links to its other slides stay, and they follow what their layouts have become
   * since they were copied.
   */
  readonly sameDocument?: boolean;
}

interface SlideImportResult {
  operations: Operation[];
  slideIds: string[];
  /** The images to add, by their new ID, with their ID in the source. */
  assetIds: Record<string, string>;
  /** Some of the slides look otherwise than the design of those beside them would make them. */
  ownDesign: boolean;
}

/** Marks the images that slides get from a layout of the document, among those of the source. */
const HERE = "\0";

/**
 * Copies slides of source in their order there, sharing their images. ids must name slides of source, each once. Links
 * between them stay. A master, a layout or an image that the document has already is not added again.
 */
export function importSlides(deck: Deck, original: Deck, ids: readonly string[], options: SlideImportOptions): SlideImportResult {
  const { index, prefix, look, fit } = options;
  const selected = new Set(ids);
  const slides = original.slides.filter((slide) => selected.has(slide.id));
  if (!slides.length || slides.length !== ids.length)
    throw new OperationError("invalid-target", `The slides to insert must be slides of the source, each once: ${ids.join(", ")}`);
  const used = (original.masterLayouts ?? []).filter(({ id }) => slides.some(({ masterLayoutId }) => masterLayoutId === id));
  const owners = (original.masters ?? []).filter(({ id }) => used.some(({ masterId }) => masterId === id));
  const slideIds = slides.map((_, i) => `${prefix}s${i}`);
  const copies = new Map(slides.map((slide, i) => [slide.id, slideIds[i]!]));
  const target = (id: string) => copies.get(id) ?? (options.sameDocument ? id : undefined);
  // Compare designs with their destination links before deciding whether an existing design can be shared. A design of this
  // document has its links already, and other slides use it too.
  const linked = <T extends SlideMaster | MasterLayout>(surface: T): T =>
    options.sameDocument ? surface : { ...surface, elements: mapSlideLinks(surface.elements, target) };
  const source = fitDocument({ ...original, slides, masters: owners.map(linked), masterLayouts: used.map(linked) }, deck.slideSize, fit);
  const copy = copier(deck);
  const operations: Operation[] = [];
  const assetIds: Record<string, string> = {};

  const sameAsset = (from: ImageAsset, to: ImageAsset) =>
    sameJson({ ...from, id: "", uri: "" }, { ...to, id: "", uri: "" }) && options.sameImage(from.id, to.id);
  const assets = new Map<string, string>();
  const asset = (sourceId: string): string => {
    if (sourceId.startsWith(HERE)) return sourceId.slice(HERE.length);
    let id = assets.get(sourceId);
    if (id) return id;
    const image = source.assets.find((image) => image.id === sourceId);
    if (!image) throw new OperationError("not-found", `The source has no image: ${sourceId}`);
    id = deck.assets.find((other) => sameAsset(image, other))?.id;
    if (!id) {
      id = `${prefix}a${source.assets.indexOf(image)}`;
      assetIds[id] = sourceId;
      operations.push({ type: "insertAsset", index: Number.MAX_SAFE_INTEGER, asset: { ...copyJson(image), id, uri: `asset:${id}` } });
    }
    assets.set(sourceId, id);
    return id;
  };
  /** Copies elements with new IDs. Their placeholders name what `sourceId` gives for their source. */
  const elementCopies = (elements: readonly SlideElement[], sourceId: (id: string) => string | undefined): SlideElement[] => {
    const copies = elements.map((element) => {
      const next = mapElementAssets(copy.element(element), asset);
      const id = next.placeholder?.sourceId && sourceId(next.placeholder.sourceId);
      return id ? { ...next, placeholder: { ...next.placeholder!, sourceId: id } } : next;
    });
    return copy.reconnect(copies, false);
  };
  const copied = (id: string) => copy.mapping.get(id);

  const masters = [...(deck.masters ?? [])];
  const layouts = [...(deck.masterLayouts ?? [])];
  /** Finds what the document has of the same content, and maps the IDs of the elements to those of the ones there. */
  const existing = <T extends SlideMaster | MasterLayout>(
    surface: T,
    candidates: readonly T[],
    describe: (surface: T, deck: Deck) => Description,
  ) => {
    const wanted = describe(surface, source);
    const same = (other: T) => {
      const found = describe(other, deck);
      const image = (id: string, i: number) => {
        const [from, to] = [source.assets.find((image) => image.id === id), deck.assets.find((image) => image.id === found.assets[i])];
        return !!from && !!to && sameAsset(from, to);
      };
      if (!sameJson(wanted.content, found.content) || !wanted.assets.every(image)) return false;
      for (const [i, id] of wanted.ids.entries()) copy.mapping.set(id, found.ids[i]!);
      return true;
    };
    // Of two that are alike, the one that the slides had in this document.
    return candidates.toSorted((a, b) => Number(b.id === surface.id) - Number(a.id === surface.id)).find(same)?.id;
  };
  const broughtMasters = new Map<string, string>();
  const bringMaster = (master: SlideMaster): string => {
    let id = broughtMasters.get(master.id);
    if (id) return id;
    id = existing(master, deck.masters ?? [], describeMaster);
    if (!id) {
      id = copy.id(master.id);
      masters.push({
        ...copyJson(master),
        id,
        theme: copyJson(master.theme ?? source.theme),
        background: mapFillAssets(master.background, asset),
        elements: elementCopies(master.elements, copied),
      });
    }
    broughtMasters.set(master.id, id);
    return id;
  };
  const broughtLayouts = new Map<string, string>();
  const bringLayout = (layout: MasterLayout): string => {
    let id = broughtLayouts.get(layout.id);
    if (id) return id;
    const master = source.masters!.find((master) => master.id === layout.masterId)!;
    const masterId = bringMaster(master);
    const there = (deck.masterLayouts ?? []).filter((other) => other.masterId === masterId);
    id = existing(layout, there, describeLayout);
    if (!id) {
      id = copy.id(layout.id);
      layouts.push({
        ...copyJson(layout),
        id,
        masterId,
        background: mapFillAssets(layout.background, asset),
        elements: elementCopies(layout.elements, copied),
      });
    }
    broughtLayouts.set(layout.id, id);
    return id;
  };

  const beside = deck.slides[index - 1] ?? deck.slides[index];
  const masterOf = (layoutId: string | undefined) => deck.masterLayouts?.find((layout) => layout.id === layoutId)?.masterId;
  const home = masterOf(beside?.masterLayoutId) ?? masterOf(deck.defaultMasterLayoutId) ?? deck.masters?.[0]?.id;
  const homeLayouts = layouts.filter((layout) => layout.masterId === home);
  const homeLayout = (layout: MasterLayout) =>
    homeLayouts.find((other) => other.name === layout.name) ??
    homeLayouts.find((other) => layoutContent(other) === layoutContent(layout)) ??
    homeLayouts.find((other) => other.id === deck.defaultMasterLayoutId) ??
    homeLayouts[0];
  const here = (layout: MasterLayout | undefined): MasterLayout | undefined => {
    const id = (id: string) => HERE + id;
    return (
      layout && {
        ...layout,
        background: mapFillAssets(layout.background, id),
        elements: layout.elements.map((el) => mapElementAssets(el, id)),
      }
    );
  };

  const sameTheme = sameJson(source.theme, deck.theme);
  let ownDesign = false;
  const inserts = source.slides.map((slide, i): Operation => {
    const layout = source.masterLayouts?.find((layout) => layout.id === slide.masterLayoutId);
    let next = slide;
    let sourceId = copied;
    const own = options.sameDocument && layouts.find(({ id }) => id === layout?.id);
    if (layout && (own || look === "document")) {
      next = moveToLayout(slide, layout, here(own || homeLayout(layout)));
      sourceId = (id) => id;
    } else if (layout) {
      next = { ...slide, masterLayoutId: bringLayout(layout) };
      ownDesign ||= broughtMasters.get(layout.masterId) !== home;
    } else if (look === "source" && !sameTheme) {
      next = resolveThemeReferences(slide, source.theme);
      ownDesign ||= !sameJson(next, slide);
    }
    const elements = elementCopies(next.elements, sourceId);
    const flow = next.layout && mapFlowLayout(next.layout, copied);
    const { layout: _, ...rest } = next;
    return {
      type: "insertSlide",
      index: index + i,
      slide: {
        ...copyJson(rest),
        id: slideIds[i]!,
        background: mapFillAssets(next.background, asset),
        elements,
        ...(flow && { layout: flow }),
      },
    };
  });
  if (layouts.length > (deck.masterLayouts?.length ?? 0))
    operations.push({ type: "setDeckProps", props: { masters, masterLayouts: layouts } });
  operations.push(...linkCopies(inserts, target));
  return { operations, slideIds, assetIds, ownDesign };
}

/** What a master or a layout is without its IDs, and the IDs in the order in which they come in it. */
interface Description {
  readonly content: unknown;
  readonly ids: readonly string[];
  readonly assets: readonly string[];
}

function describe(surface: SlideMaster | MasterLayout, outer: readonly string[], rest: object): Description {
  const names = new Map(outer.map((id, i) => [id, `master ${i}`]));
  const ids: string[] = [],
    assets: string[] = [];
  const name = (id: string): string => {
    let known = names.get(id);
    if (!known) {
      known = String(ids.push(id));
      names.set(id, known);
    }
    return known;
  };
  const asset = (id: string) => String(assets.push(id));
  const named = <T extends { id: string }>(items: readonly T[]) => items.map((item) => ({ ...item, id: name(item.id) }));
  const elements = mapElements(
    surface.elements.map((element) => mapElementAssets(element, asset)),
    (element) => {
      const id = name(element.id);
      const next = mapElementReferences(element, (reference) => name(reference.id));
      return {
        ...next,
        id,
        ...(next.type === "table" && { cells: named(next.cells), rows: named(next.rows), columns: named(next.columns) }),
        ...(next.placeholder?.sourceId && { placeholder: { ...next.placeholder, sourceId: name(next.placeholder.sourceId) } }),
      } as SlideElement;
    },
  );
  const background = mapFillAssets(surface.background, asset);
  return { content: { ...surface, ...rest, id: "", background, elements }, ids, assets };
}
const describeMaster = (master: SlideMaster, deck: Deck): Description => describe(master, [], { theme: master.theme ?? deck.theme });
const describeLayout = (layout: MasterLayout, deck: Deck): Description => {
  const master = deck.masters!.find((master) => master.id === layout.masterId)!;
  return describe(layout, describeMaster(master, deck).ids, { masterId: "" });
};
