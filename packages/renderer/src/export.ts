import {
  applyOperation,
  createEmptyDeck,
  createSlide,
  type Deck,
  locateElement,
  moveBy,
  OperationError,
  pasteElements,
  type SlideElement,
  slideTheme,
} from "@ptica/core/app-api";
import { isElementVisible, masterGraphics, visualBounds } from "@ptica/core/engine";
import { refreshTextLayout } from "./alignment.ts";
import { prepareCustomAssetSelection } from "./custom-static.ts";
import { freezeExportStyles } from "./export-style.ts";
import { encodePng } from "./png.ts";
import { type RenderOptions, renderSlide } from "./render.ts";

/** 独立した描画をラスタ化する。画像URLは自己完結したdata URLで渡す。 */
export async function renderSlidePng(deck: Deck, slideId: string, options: RenderOptions = {}): Promise<Uint8Array> {
  const canvas = await renderSlideCanvas(deck, slideId, options);
  return encodePng(canvas);
}

/** What an output of several slides takes besides the options of the drawing. */
export interface SlideOutputOptions extends RenderOptions {
  /** Takes the slides that a presentation skips too. Files to hand out leave them out by default. */
  includeHidden?: boolean;
  /** Runs before each slide is drawn, with its place among the slides of the output, from 1, and their number. */
  onProgress?: (current: number, total: number) => void;
}

/** The IDs of the slides that an output of the document holds. */
export function outputSlideIds(deck: Deck, { includeHidden }: SlideOutputOptions): string[] {
  const ids = deck.slides.filter((slide) => includeHidden || !slide.hidden).map((slide) => slide.id);
  if (!ids.length) throw new OperationError("not-found", "No slides to export.");
  return ids;
}

/** A PNG picture of each slide, in the order of the document. */
export async function renderSlidePngs(deck: Deck, options: SlideOutputOptions = {}): Promise<{ slideId: string; data: Uint8Array }[]> {
  const ids = outputSlideIds(deck, options);
  // The slides share the images of the custom elements.
  const prepared = await prepareStaticRender(deck, options, ids);
  const pictures: { slideId: string; data: Uint8Array }[] = [];
  for (const [index, slideId] of ids.entries()) {
    options.onProgress?.(index + 1, ids.length);
    pictures.push({ slideId, data: await encodePng(await renderPreparedSlideCanvas(prepared.deck, slideId, prepared.options)) });
  }
  return pictures;
}

/** 選択要素を透明背景のPNGにする。widthは長辺の最大px数。元の文書の寸法は変えない。 */
export async function renderElementsPng(deck: Deck, ids: string[], options: RenderOptions = {}): Promise<Uint8Array> {
  const maximum = options.width ?? 1280;
  if (!Number.isInteger(maximum) || maximum < 1 || maximum > 4096)
    throw new OperationError("invalid-size", "The longer image side must be 1 to 4096 px.");
  const found = ids.length ? locateElement(deck, ids[0]!) : undefined;
  const slide = found && deck.slides[found.slideIndex];
  if (!slide) throw new OperationError("not-found", "Select the elements to copy.");
  let snapshot: Deck = {
    ...createEmptyDeck(),
    theme: slideTheme(deck, slide),
    slides: [{ ...createSlide("clipboard"), background: { kind: "none" } }],
  };
  const copied = pasteElements(snapshot, "clipboard", deck, ids, 0, 0);
  for (const op of copied.operations) snapshot = applyOperation(snapshot, op).deck;
  const resolveAssetUrl = options.resolveAssetUrl;
  const prepared = await prepareStaticRender(
    snapshot,
    { ...options, resolveAssetUrl: (asset) => resolveAssetUrl?.({ ...asset, id: copied.assetIds[asset.id] ?? asset.id }) ?? "" },
    "clipboard",
  );
  const elements = prepared.deck.slides[0]!.elements,
    bounds = elements.map(visualBounds);
  const x = Math.min(...bounds.map((b) => b.x)),
    y = Math.min(...bounds.map((b) => b.y));
  const cx = Math.max(1, Math.max(...bounds.map((b) => b.x + b.cx)) - x),
    cy = Math.max(1, Math.max(...bounds.map((b) => b.y + b.cy)) - y);
  // 文書としての検証後に描画専用の領域を設定する。スライドの最小寸法より小さい選択にも対応する。
  snapshot = { ...prepared.deck, slideSize: { cx, cy } };
  for (const op of moveBy(
    snapshot,
    elements.map((el) => el.id),
    -x,
    -y,
  ))
    snapshot = applyOperation(snapshot, op).deck;
  snapshot = { ...snapshot, slideSize: { cx: Math.max(cx, Math.ceil(cy / maximum)), cy: Math.max(cy, Math.ceil(cx / maximum)) } };
  const width = Math.max(1, Math.floor(maximum * Math.min(1, snapshot.slideSize.cx / snapshot.slideSize.cy)));
  return encodePng(await renderPreparedSlideCanvas(snapshot, "clipboard", { ...prepared.options, width }));
}

async function renderSlideCanvas(deck: Deck, slideId: string, options: RenderOptions = {}): Promise<HTMLCanvasElement> {
  const prepared = await prepareStaticRender(deck, options, slideId);
  return renderPreparedSlideCanvas(prepared.deck, slideId, prepared.options);
}

/** PDFの全ページで同じ派生画像を共有するため、準備とページ描画を分ける。 */
export async function prepareStaticRender(deck: Deck, options: RenderOptions, selection?: string | readonly string[]) {
  const selected = selection === undefined ? undefined : new Set(typeof selection === "string" ? [selection] : selection);
  const slides = selected === undefined ? deck.slides : deck.slides.filter((slide) => selected.has(slide.id));
  if (selected !== undefined && !slides.length) throw new OperationError("not-found", "No slides to export.");
  const ids = new Set<string>();
  const visit = (elements: SlideElement[]) => {
    for (const element of elements) {
      if (!isElementVisible(deck, element)) continue;
      if (element.type === "custom") ids.add(element.id);
      if (element.type === "group") visit(element.children);
    }
  };
  for (const slide of slides) visit([...masterGraphics(deck, slide), ...slide.elements]);
  const prepared = await prepareCustomAssetSelection(deck, {}, options, ids);
  deck = prepared.deck;
  const originalResolver = options.resolveAssetUrl;
  options = {
    ...options,
    customInteractive: false,
    resolveAssetUrl: (asset) => {
      const bytes = prepared.images[asset.id];
      if (!bytes) return originalResolver?.(asset) ?? "";
      let binary = "";
      for (const byte of bytes) binary += String.fromCharCode(byte);
      return `data:${asset.mimeType};base64,${btoa(binary)}`;
    },
  };
  return { deck, options };
}

/** inspect は配置が確定した描画を、CSSの固定で書き換える前に読むために呼ぶ。 */
export async function renderPreparedSlideCanvas(
  deck: Deck,
  slideId: string,
  options: RenderOptions,
  inspect?: (node: HTMLElement) => void,
): Promise<HTMLCanvasElement> {
  const doc = options.document ?? document,
    slide = deck.slides.find((s) => s.id === slideId);
  if (!slide) throw new OperationError("not-found", "No slide to export.");
  const width = options.width ?? 1280,
    height = Math.round((width * deck.slideSize.cy) / deck.slideSize.cx);
  if (!Number.isInteger(width) || width < 1 || width > 4096 || height < 1 || height > 4096)
    throw new OperationError("invalid-size", "Each image side must be 1 to 4096 px.");
  await doc.fonts.ready;
  const errors: unknown[] = [];
  const view = renderSlide(deck, slide, {
    ...options,
    width,
    document: doc,
    showOutsideSlide: false,
    showPlaceholders: false,
    onCustomRenderError: (id, error) => {
      errors.push(error);
      options.onCustomRenderError?.(id, error);
    },
  });
  const node = view.element;
  const host = doc.createElement("div");
  Object.assign(host.style, { position: "fixed", left: "-100000px", top: "0", pointerEvents: "none" });
  host.append(node);
  doc.body.append(host);
  try {
    if (errors.length) throw new OperationError("render-failed", `Cannot export custom elements: ${errors.map(String).join(" / ")}`);
    for (const img of node.querySelectorAll("img")) {
      if (!/^data:image\/(png|jpeg|gif|svg\+xml);base64,/.test(img.src))
        throw new OperationError("unsupported-media", "Image export requires PNG, JPEG, GIF, or SVG data URLs.");
      await img.decode();
    }
    refreshTextLayout(node);
    inspect?.(node);
    const stylesheet = freezeExportStyles(node);
    const serializer = new doc.defaultView!.XMLSerializer();
    const xml = serializer.serializeToString(node);
    const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}">${serializer.serializeToString(stylesheet)}<foreignObject width="100%" height="100%">${xml}</foreignObject></svg>`;
    const image = doc.createElement("img");
    image.src = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`;
    await image.decode();
    const canvas = doc.createElement("canvas");
    canvas.width = width;
    canvas.height = height;
    const ctx = canvas.getContext("2d");
    if (!ctx) throw new OperationError("render-failed", "Cannot create a canvas for image export.");
    ctx.drawImage(image, 0, 0);
    return canvas;
  } finally {
    view.dispose();
    host.remove();
  }
}
