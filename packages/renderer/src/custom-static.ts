import {
  customElements,
  customFallbackImage,
  type Deck,
  type Diagnostic,
  type ImageAsset,
  locateElement,
  slideTheme,
  validateDeck,
} from "@ptica/core/app-api";
import { customRenderSource } from "@ptica/core/engine";
import { type RenderOptions, reportCustomWarning } from "./render.ts";

export interface PreparedCustomDocument {
  deck: Deck;
  images: Record<string, Uint8Array>;
  diagnostics: Diagnostic[];
}

/** 文書版を固定して派生画像を準備する。編集用の文書・履歴・画像バッファは変更しない。 */
export async function prepareCustomAssets(
  deck: Deck,
  images: Record<string, Uint8Array>,
  options: RenderOptions = {},
  purpose: "document" | "export" = "document",
): Promise<PreparedCustomDocument> {
  return prepareCustomAssetSelection(deck, images, options, purpose);
}

/** 画像・PDF出力では描画対象だけを準備し、参照解決に使う文書全体は保持する。 */
export async function prepareCustomAssetSelection(
  deck: Deck,
  images: Record<string, Uint8Array>,
  options: RenderOptions,
  purpose: "document" | "export",
  elementIds?: ReadonlySet<string>,
): Promise<PreparedCustomDocument> {
  const next = structuredClone(deck);
  const bytes: Record<string, Uint8Array> = Object.create(null);
  for (const [id, data] of Object.entries(images)) bytes[id] = data.slice();
  const diagnostics: Diagnostic[] = [];
  for (const element of customElements(next)) {
    if (elementIds && !elementIds.has(element.id)) continue;
    const renderer = options.customRenderers?.get(element.extension);
    const supported = renderer?.version === element.dataVersion;
    const staticRenderer = supported ? renderer.static : undefined;
    const current = customFallbackImage(element, next);
    if (!staticRenderer) {
      if (current && !bytes[current.assetId] && !options.resolveAssetUrl) throw new Error(`Fallback image data is missing: ${element.id}`);
      if (!supported && !current) {
        const message = `No renderer or valid fallback image for the custom element: ${element.id}`;
        if (purpose === "export") throw new Error(message);
        diagnostics.push({ severity: "warning", code: "custom-image-unavailable", message, path: ["elements", element.id] });
        continue;
      }
      if (!supported)
        diagnostics.push({
          severity: "warning",
          code: "custom-fallback",
          message: "Used the saved fallback image.",
          path: ["elements", element.id],
        });
      continue;
    }
    if (current && element.fallback?.renderer === staticRenderer.revision && (bytes[current.assetId] || options.resolveAssetUrl)) continue;
    const doc = options.document ?? globalThis.document;
    if (!doc) throw new Error("Rendering a new fallback image requires a browser Document.");
    await doc.fonts.ready;
    const source = customRenderSource(element, next, staticRenderer.revision);
    const renderErrors: unknown[] = [];
    // 画面の描画と同じく、要素のあるスライドのテーマ（マスターの配色・フォント）を渡す。
    const located = locateElement(next, element.id);
    const slide = located ? next.slides[located.slideIndex] : undefined;
    const result = await staticRenderer.render(structuredClone(element), {
      document: doc,
      deck: structuredClone(next),
      ...(slide ? { theme: slideTheme(next, slide) } : {}),
      scale: 1 / 9525,
      viewId: `static-${element.id}`,
      interactive: false,
      reportError: (error) => {
        renderErrors.push(error);
      },
      reportWarning: (message) => {
        diagnostics.push({ severity: "warning", code: "custom-render-warning", message, path: ["elements", element.id] });
        reportCustomWarning(options, element.id, message);
      },
      pixelRatio: 2,
    });
    if (renderErrors.length) throw new Error(`Cannot render the static image of ${element.id}: ${renderErrors.map(String).join(" / ")}`);
    if (
      !Number.isInteger(result.pixelWidth) ||
      !Number.isInteger(result.pixelHeight) ||
      result.pixelWidth < 1 ||
      result.pixelHeight < 1 ||
      result.pixelWidth > 8192 ||
      result.pixelHeight > 8192
    )
      throw new Error(`Invalid static image dimensions: ${element.id}`);
    const signature = [137, 80, 78, 71, 13, 10, 26, 10];
    if (result.data.length < 24 || signature.some((v, i) => result.data[i] !== v))
      throw new Error(`The static image must be a PNG: ${element.id}`);
    const header = new DataView(result.data.buffer, result.data.byteOffset, result.data.byteLength);
    if (header.getUint32(16) !== result.pixelWidth || header.getUint32(20) !== result.pixelHeight)
      throw new Error(`The PNG dimensions do not match: ${element.id}`);
    let id = `snapshot-${source}`,
      suffix = 0;
    while (next.assets.some((asset) => asset.id === id)) id = `snapshot-${source}-${++suffix}`;
    const asset: ImageAsset = {
      id,
      kind: "image",
      mimeType: "image/png",
      uri: `asset:${id}`,
      pixelWidth: result.pixelWidth,
      pixelHeight: result.pixelHeight,
    };
    let assetKey = element.fallback?.assetKey ?? "ptica.snapshot";
    if (!element.fallback) while (Object.hasOwn(element.references.assets, assetKey)) assetKey += ".snapshot";
    if (assetKey === "__proto__")
      Object.defineProperty(element.references.assets, assetKey, {
        value: id,
        writable: true,
        enumerable: true,
        configurable: true,
      });
    else element.references.assets[assetKey] = id;
    element.fallback = { assetKey, source, renderer: staticRenderer.revision };
    next.assets.push(asset);
    bytes[id] = result.data.slice();
  }
  const errors = (options.validateDocument ?? validateDeck)(next).filter((diagnostic) => diagnostic.severity === "error");
  if (errors.length) throw new Error(errors.map((error) => error.message).join(" / "));
  return { deck: next, images: bytes, diagnostics };
}
