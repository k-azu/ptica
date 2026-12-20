import {
  type CustomElement,
  createImage,
  customElements,
  type Deck,
  type Diagnostic,
  type ImageAsset,
  type ImageElement,
  locateElement,
  OperationError,
  type Slide,
  type SlideElement,
  slideTheme,
  themedDeck,
  validateDeck,
} from "@ptica/core/app-api";
import { customRenderSource } from "@ptica/core/engine";
import type { CustomRenderer } from "./custom.ts";
import { type RenderOptions, reportCustomWarning } from "./render.ts";
import { EMU_PER_PX } from "./units.ts";

/** A copy of a document with the custom elements that an output draws replaced by their static images. */
export interface PreparedCustomDocument {
  deck: Deck;
  images: Record<string, Uint8Array>;
  diagnostics: Diagnostic[];
}

/**
 * Draws the static images of the custom elements with the given IDs, and gives a copy of the document with those
 * elements replaced by the images. It throws for an element that it cannot draw.
 */
export type DrawStaticImages = (
  deck: Deck,
  images: Readonly<Record<string, Uint8Array>>,
  ids: ReadonlySet<string>,
) => Promise<PreparedCustomDocument>;

type StaticRenderer = NonNullable<CustomRenderer["static"]>;
interface Drawing {
  image: { data: Uint8Array; pixelWidth: number; pixelHeight: number };
  warnings: string[];
}
/** A custom element to draw. The key names what its image depends on: its source and the theme of its slide. */
interface Job {
  element: CustomElement;
  renderer: StaticRenderer;
  source: string;
  key: string;
  slide: Slide | undefined;
}

// A chart draws on the page and encodes its PNG in a Worker, so a few charts at once keep both busy.
const LANES = 4;

/**
 * The static images of the custom elements of one document, kept for each state of an element. Fill it while the user
 * pauses, so that an output draws only the elements changed since.
 */
export class StaticImageCache {
  readonly #drawings = new Map<string, Promise<Drawing>>();

  /** Prepares the elements as prepareCustomAssetSelection does, with the images that the cache holds. */
  draw(
    deck: Deck,
    images: Readonly<Record<string, Uint8Array>>,
    options: RenderOptions,
    ids?: ReadonlySet<string>,
  ): Promise<PreparedCustomDocument> {
    return prepare(deck, images, options, ids, this.#drawings);
  }

  /**
   * Draw the images that the custom elements of the document need and the cache lacks, one at a time after the other work
   * of the page, and forget the images that the document no longer uses. Stops when `signal` aborts.
   */
  async fill(deck: Deck, options: RenderOptions = {}, signal?: AbortSignal): Promise<void> {
    const doc = options.document ?? globalThis.document;
    if (!doc) return;
    const drawings = this.#drawings;
    const jobs: Job[] = [];
    for (const element of customElements(deck)) {
      const renderer = options.customRenderers?.get(element.extension);
      const staticRenderer = renderer?.version === element.dataVersion ? renderer.static : undefined;
      if (staticRenderer) jobs.push(plan(element, staticRenderer, deck));
    }
    const used = new Set(jobs.map((job) => job.key));
    for (const key of drawings.keys()) if (!used.has(key)) drawings.delete(key);
    let shared: Deck | undefined;
    for (const job of jobs) {
      if (drawings.has(job.key)) continue;
      await yieldToPage(doc);
      if (signal?.aborted) return;
      await doc.fonts.ready;
      shared ??= structuredClone(deck);
      // An output draws a failed image again and reports the error.
      await drawCached(drawings, job, shared, doc).catch(() => {});
    }
  }
}

function plan(element: CustomElement, renderer: StaticRenderer, deck: Deck): Job {
  const source = customRenderSource(element, deck, renderer.revision);
  const located = locateElement(deck, element.id);
  const slide = located ? deck.slides[located.slideIndex] : undefined;
  // The source covers the theme of the document. An element on a slide with another theme draws with that theme.
  const themed = slide ? themedDeck(deck, slide.id) : deck;
  return { element, renderer, source, key: themed === deck ? source : customRenderSource(element, themed, renderer.revision), slide };
}

function drawCached(drawings: Map<string, Promise<Drawing>> | undefined, job: Job, deck: Deck, doc: Document): Promise<Drawing> {
  const cached = drawings?.get(job.key);
  if (cached) return cached;
  const drawing = draw(job, deck, doc);
  if (drawings) {
    drawings.set(job.key, drawing);
    drawing.catch(() => {
      if (drawings.get(job.key) === drawing) drawings.delete(job.key);
    });
  }
  return drawing;
}

async function draw({ element, renderer, slide }: Job, deck: Deck, doc: Document): Promise<Drawing> {
  const warnings: string[] = [],
    errors: unknown[] = [];
  // Pass the theme of the slide of the element, the colors and fonts of its master, as the page does. An element on no slide
  // draws with the theme of the deck, which the cache key covers.
  let image: Awaited<ReturnType<typeof renderer.render>>;
  try {
    image = await renderer.render(structuredClone(element), {
      document: doc,
      deck,
      theme: slide ? slideTheme(deck, slide) : deck.theme,
      scale: 1 / EMU_PER_PX,
      viewId: `static-${element.id}`,
      interactive: false,
      reportError: (error) => {
        errors.push(error);
      },
      reportWarning: (message) => {
        warnings.push(message);
      },
      pixelRatio: 2,
    });
  } catch (error) {
    // An error that names no code, such as one from a library the renderer uses, gets one, as in Editor.command.
    if (error instanceof OperationError) throw error;
    throw new OperationError("render-failed", error instanceof Error ? error.message : String(error), { cause: error });
  }
  if (errors.length)
    throw new OperationError("render-failed", `Cannot render the static image of ${element.id}: ${errors.map(String).join(" / ")}`);
  if (
    !Number.isInteger(image.pixelWidth) ||
    !Number.isInteger(image.pixelHeight) ||
    image.pixelWidth < 1 ||
    image.pixelHeight < 1 ||
    image.pixelWidth > 8192 ||
    image.pixelHeight > 8192
  )
    throw new OperationError("invalid-size", `Invalid static image dimensions: ${element.id}`);
  const signature = [137, 80, 78, 71, 13, 10, 26, 10];
  if (image.data.length < 24 || signature.some((v, i) => image.data[i] !== v))
    throw new OperationError("render-failed", `The static image must be a PNG: ${element.id}`);
  const header = new DataView(image.data.buffer, image.data.byteOffset, image.data.byteLength);
  if (header.getUint32(16) !== image.pixelWidth || header.getUint32(20) !== image.pixelHeight)
    throw new OperationError("render-failed", `The PNG dimensions do not match: ${element.id}`);
  return { image, warnings };
}

/**
 * Resolves after the work that the page has waiting, such as input and painting, so that filling a cache leaves editing
 * responsive. A VS Code webview does not always get idle callbacks, so this does not wait for one.
 */
function yieldToPage(doc: Document): Promise<void> {
  const scheduler = (doc.defaultView as { scheduler?: { postTask(task: () => void, options: { priority: string }): Promise<void> } } | null)
    ?.scheduler;
  return scheduler ? scheduler.postTask(() => {}, { priority: "background" }) : new Promise((resolve) => setTimeout(resolve, 0));
}

/** Run the jobs a few at a time and give their results in order. Stops taking jobs when one fails. */
async function inLanes<T, R>(items: readonly T[], run: (item: T) => Promise<R>): Promise<R[]> {
  const results: R[] = [];
  let taken = 0,
    failed = false;
  const lane = async () => {
    while (!failed && taken < items.length) {
      const index = taken++;
      try {
        results[index] = await run(items[index]!);
      } catch (error) {
        failed = true;
        throw error;
      }
    }
  };
  await Promise.all(Array.from({ length: Math.min(LANES, items.length) }, lane));
  return results;
}

/** Prepares the static images of every custom element of the document. */
export async function prepareCustomAssets(
  deck: Deck,
  images: Record<string, Uint8Array>,
  options: RenderOptions = {},
): Promise<PreparedCustomDocument> {
  return prepareCustomAssetSelection(deck, images, options);
}

/**
 * Prepares the static images of the custom elements with the given IDs, or of all of them, with options.drawStaticImages
 * when it is given. The copy keeps the whole document, which the elements can refer to.
 */
export async function prepareCustomAssetSelection(
  deck: Deck,
  images: Record<string, Uint8Array>,
  options: RenderOptions,
  ids?: ReadonlySet<string>,
): Promise<PreparedCustomDocument> {
  if (!options.drawStaticImages) return prepare(deck, images, options, ids);
  return options.drawStaticImages(deck, images, ids ?? new Set(customElements(deck).map((element) => element.id)));
}

async function prepare(
  deck: Deck,
  images: Readonly<Record<string, Uint8Array>>,
  options: RenderOptions,
  ids: ReadonlySet<string> | undefined,
  drawings?: Map<string, Promise<Drawing>>,
): Promise<PreparedCustomDocument> {
  const next = structuredClone(deck);
  const bytes: Record<string, Uint8Array> = Object.create(null);
  for (const [id, data] of Object.entries(images)) bytes[id] = data.slice();
  const diagnostics: Diagnostic[] = [];
  const jobs: Job[] = [];
  for (const element of customElements(next)) {
    if (ids && !ids.has(element.id)) continue;
    const renderer = options.customRenderers?.get(element.extension);
    if (renderer?.version !== element.dataVersion)
      throw new OperationError("missing-renderer", `No renderer for the custom element: ${element.id}`);
    if (renderer.static) jobs.push(plan(element, renderer.static, next));
  }
  const doc = options.document ?? globalThis.document;
  if (jobs.length) {
    if (!doc) throw new OperationError("render-failed", "Drawing a static image requires a browser Document.");
    await doc.fonts.ready;
  }
  const shared = jobs.length ? structuredClone(next) : next;
  const drawn = await inLanes(jobs, (job) => drawCached(drawings, job, shared, doc));
  const replaced = new Map<string, ImageElement>();
  for (const [index, { element, source }] of jobs.entries()) {
    const { image, warnings } = drawn[index]!;
    for (const message of warnings) {
      diagnostics.push({ severity: "warning", code: "custom-render-warning", message, path: ["elements", element.id] });
      reportCustomWarning(options, element.id, message);
    }
    let id = `snapshot-${source}`,
      suffix = 0;
    while (next.assets.some((asset) => asset.id === id)) id = `snapshot-${source}-${++suffix}`;
    const asset: ImageAsset = {
      id,
      kind: "image",
      mimeType: "image/png",
      uri: `asset:${id}`,
      pixelWidth: image.pixelWidth,
      pixelHeight: image.pixelHeight,
    };
    next.assets.push(asset);
    bytes[id] = image.data.slice();
    const { name, role, description, frame, placeholder } = element;
    replaced.set(element.id, createImage(element.id, id, frame, { name, role, description, ...(placeholder ? { placeholder } : {}) }));
    diagnostics.push({
      severity: "warning",
      code: "custom-rasterized",
      message: "Drew the custom element as a static image.",
      path: ["elements", element.id],
    });
  }
  if (replaced.size) {
    const swap = (elements: SlideElement[]): SlideElement[] =>
      elements.map(
        (element) => replaced.get(element.id) ?? (element.type === "group" ? { ...element, children: swap(element.children) } : element),
      );
    for (const surface of [...next.slides, ...(next.masters ?? []), ...(next.masterLayouts ?? [])])
      surface.elements = swap(surface.elements);
  }
  const errors = (options.validateDocument ?? validateDeck)(next).filter((diagnostic) => diagnostic.severity === "error");
  if (errors.length) throw new OperationError("invalid-document", errors.map((error) => error.message).join(" / "));
  return { deck: next, images: bytes, diagnostics };
}
