// Draws a slide with DOM and SVG. It has no editing operations: when it draws the text being edited again, it keeps the
// editable node and replaces only what it holds, so that the caret and the composition stay.
import {
  type Color,
  type ImageAsset,
  type JsonValue,
  type Line,
  OperationError,
  type Paragraph,
  type Placeholder,
  resolveColor,
  type Surface,
  sameJson,
  slideTheme,
  type TextBody,
} from "@ptica/core/app-api";
import type { Deck, ImageElement, ShapeElement, SlideElement, SlideMaster } from "@ptica/core/drawing";
import {
  dateFieldText,
  isElementVisible,
  isLineGeometry,
  isSlide,
  localBounds,
  masterGraphics,
  presetOutline,
  shapeOutline,
  shapeTextRect,
  shownElements,
  surfaceMaster,
  surfaceSource,
  tableCellFrame,
} from "@ptica/core/engine";
import { alignParagraphs } from "./alignment.ts";
import type { CustomRendererRegistry, CustomRenderInstance } from "./custom.ts";
import { gradientFillTile, hasGradientTile } from "./gradient-fill.ts";
import { gradientStops } from "./gradient-stops.ts";
import { imageFillTile } from "./image-fill.ts";
import { dashLengths, lineEndShape } from "./line-shape.ts";
import type { FontMetricsProvider } from "./metrics.ts";
import { pathGradientMarkup } from "./path-gradient.ts";
import { pathGradientGeometry, patternCells } from "./pattern.ts";
import { cssColor, cssFill, gradientDirection } from "./style.ts";
import { renderTextBody, type TextContext, textContext } from "./text.ts";
import { createUnits, EMU_PER_PX, type Units } from "./units.ts";

export interface RenderOptions {
  validateDocument?: (deck: Deck) => import("@ptica/core").Diagnostic[];
  /** 図解中の本文にDrawingMLの図解用行送りを適用する。登録されないグループは通常の子として描く。 */
  diagramTextIds?: (group: import("@ptica/core/drawing").GroupElement) => ReadonlySet<string> | undefined;
  customRenderers?: CustomRendererRegistry;
  /** 閲覧時はtrue、編集時は内部操作中の要素だけtrueを返す。 */
  customInteractive?: boolean | ((elementId: string) => boolean);
  /**
   * Draws the static images that an output, such as a PDF or a PPTX, shows in place of custom elements. Without it, the
   * output draws them on this page.
   */
  drawStaticImages?: import("./custom-static.ts").DrawStaticImages;
  onCustomRenderError?: (elementId: string, error: unknown) => void;
  onCustomRenderWarning?: (elementId: string, message: string) => void;
  /** 編集用の作業領域にスライド外の要素も表示する。出力・サムネイルの既定はfalse。 */
  showOutsideSlide?: boolean;
  /** Shows the prompts of empty placeholders, for the screen where a person fills them in. */
  showPlaceholders?: boolean;
  /** 自動の日付に使う現在時刻。省略時は実行環境の時計。 */
  now?: () => Date;
  /** スライドの幅（px）。既定は 96dpi の等倍（16:9 で 1280px）。 */
  width?: number;
  /**
   * Returns the URL of an image asset. Without it, a frame stands in for each image. `embedded` asks for a data: URL,
   * since the image goes into an SVG image, where a browser loads nothing else.
   */
  resolveAssetUrl?: (asset: ImageAsset, embedded?: boolean) => string;
  document?: Document;
  /**
   * フォントの上下の高さ（em 単位）を返す。省略すると、ブラウザが報告する寸法（Canvas）を使う。
   * Windows のブラウザは PowerPoint と同じ OS/2 の usWin の値を報告する。他の環境で同じ配置にしたいときに、
   * フォントファイルから読んだ値を渡す。
   */
  fontMetrics?: FontMetricsProvider;
  /** The text that the renderer draws. A label left out keeps its default. */
  labels?: Partial<RenderLabels>;
}

/** Text that the renderer draws. The defaults are Japanese, like the reference editor UI. */
export interface RenderLabels {
  /** The text in place of a custom element that cannot be drawn, from its extension. Outputs such as a PDF show it too. */
  unsupportedElement(extension: string): string;
  /** The prompt in the first paragraph of an empty placeholder whose layout gives none, by the kind of the placeholder. */
  placeholder(kind: Placeholder["kind"]): string;
  /** The label in each later paragraph of an empty placeholder, from the level of the paragraph counted from 0. */
  placeholderLevel(level: number): string;
}

const PLACEHOLDER_PROMPTS: Partial<Record<Placeholder["kind"], string>> = {
  title: "タイトルを入力",
  body: "本文を入力",
  picture: "ダブルクリックして画像を挿入",
  footer: "フッター",
  date: "日付",
};

const DEFAULT_LABELS: RenderLabels = {
  unsupportedElement: (extension) => `未対応の要素: ${extension}`,
  placeholder: (kind) => PLACEHOLDER_PROMPTS[kind] ?? "テキストを入力",
  placeholderLevel: (level) => `${level + 1}段目`,
};

const SVG_NS = "http://www.w3.org/2000/svg";

let nextViewId = 0;

interface Context extends TextContext {
  viewId: string;
  deck: Deck;
  options: RenderOptions;
  labels: RenderLabels;
  customInstances: Map<string, { extension: string; version: number; instance: CustomRenderInstance }>;
  imageUrl: (assetId: string, embedded?: boolean) => string | undefined;
  /** The drawn surface is a layout or master, whose placeholders hold the prompts. */
  design: boolean;
  /** The prompt that the layout of the slide gives an empty placeholder. */
  layoutPrompt: (element: SlideElement) => string | undefined;
}

/** An element as it was drawn, with the prompt that it took from the layout. */
interface Drawn {
  readonly element: SlideElement;
  readonly node: HTMLElement;
  readonly prompt: string | undefined;
}

const hasText = ({ inlines }: Paragraph) => inlines.some((inline) => inline.type !== "text" || inline.text);

/** The prompt of a placeholder of a layout, with a line for each paragraph that has text. */
const promptText = ({ paragraphs }: TextBody) =>
  paragraphs
    .filter(hasText)
    .map(({ inlines }) => inlines.map((inline) => (inline.type === "text" ? inline.text : " ")).join(""))
    .join("\n");

/**
 * Draw a slide, or a layout or a master by itself, and return its view. Each drawn element carries data-element-id, and a
 * later element in the array lies in front. Call dispose when the slide leaves the page, which releases what the
 * renderers of custom elements hold.
 */
export function renderSlide(deck: Deck, slide: Surface, options: RenderOptions = {}): SlideView {
  const view = createSlideView(options);
  view.update(deck, slide);
  return view;
}

/** 表示を保持して、文書の変わったところだけ描き直すスライドの表示。 */
export interface SlideView {
  /** 描いたスライドの要素。update しても同じ要素のまま、中身の変わった部分だけが置き換わる。 */
  readonly element: HTMLElement;
  /**
   * スライドを描き直す。Editor の文書は変わっていない部分を同じオブジェクトのまま共有するので、
   * 前回と同じオブジェクトの要素は DOM をそのまま使い、変わった要素だけを描く。
   */
  update(deck: Deck, slide: Surface): void;
  /** 要素の DOM を利用側が書き換えたとき（テキストの編集の後など）に、次の update で描き直させる。省くと全部。 */
  invalidate(elementId?: string): void;
  /** 仮想化で非表示にするときに内容と拡張リソースを解放する。再びupdateできる。 */
  clear(): void;
  captureCustomData(elementId: string): Promise<JsonValue>;
  dispose(): void;
}

function reportCustomError(options: RenderOptions, id: string, error: unknown): void {
  try {
    options.onCustomRenderError?.(id, error);
  } catch (reportError) {
    console.error("Failed to report a custom renderer error.", reportError);
  }
}

export function reportCustomWarning(options: RenderOptions, id: string, message: string): void {
  try {
    options.onCustomRenderWarning?.(id, message);
  } catch (error) {
    console.error("Failed to report a custom renderer warning.", error);
  }
}

export function createSlideView(options: RenderOptions = {}): SlideView {
  const doc = options.document ?? globalThis.document;
  const customInstances: Context["customInstances"] = new Map();
  let disposed = false;
  const viewId = `cx-view-${++nextViewId}`;
  const labels: RenderLabels = { ...DEFAULT_LABELS, ...options.labels };
  const root = doc.createElement("div");
  root.className = "cx-slide";
  // 合成前の文字の座標丸めを避け、SVG経由のPNGと同じ小数位置で描く。
  // 段落ごとのレイヤー指定ではなく、スライド単位で合成を準備する。
  root.style.willChange = "transform";
  // A host such as a button centers inline content. Custom elements lay out their content from the left, as on a canvas.
  root.style.textAlign = "left";
  // 通信で参照が失われても同じ内容のDOMを保持する。通常の編集では参照一致で比較を省く。
  let nodes = new Map<string, Drawn>();
  let previousSlide: Surface | undefined;
  let previousElements: readonly SlideElement[] = [];
  let previousCommon: SlideElement[] | undefined;
  let previousDeck: Deck | undefined;
  let condition:
    | {
        theme: Deck["theme"];
        size: Deck["slideSize"];
        assets: Deck["assets"];
        numbering: boolean;
        strictFirstAndLastChars: boolean;
        master?: SlideMaster;
        source?: Surface;
      }
    | undefined;
  const clear = () => {
    for (const [id, entry] of customInstances) {
      try {
        entry.instance.dispose();
      } catch (error) {
        reportCustomError(options, id, error);
      }
    }
    customInstances.clear();
    nodes.clear();
    root.replaceChildren();
    previousSlide = undefined;
    previousCommon = undefined;
    previousDeck = undefined;
    condition = undefined;
  };
  const disposeDetachedCustom = () => {
    for (const [id, entry] of customInstances)
      if (!root.contains(entry.instance.element)) {
        try {
          entry.instance.dispose();
        } catch (error) {
          reportCustomError(options, id, error);
        } finally {
          customInstances.delete(id);
        }
      }
  };
  return {
    element: root,
    clear,
    async captureCustomData(elementId) {
      const entry = customInstances.get(elementId);
      if (disposed || !entry?.instance.captureData)
        throw new OperationError("unsupported-view-state", "The view state of this element cannot be saved.");
      const data = await entry.instance.captureData();
      if (disposed || customInstances.get(elementId) !== entry)
        throw new OperationError("view-changed", "The view changed while its state was being captured.");
      return structuredClone(data);
    },
    update(deck, slide) {
      if (disposed) throw new OperationError("view-disposed", "A disposed slide view cannot be updated.");
      const refreshCustom = previousDeck !== deck;
      const theme = slideTheme(deck, slide);
      const width = options.width ?? deck.slideSize.cx / EMU_PER_PX;
      const units = createUnits(deck.slideSize.cx > 0 ? width / deck.slideSize.cx : 1 / EMU_PER_PX);
      const source = surfaceSource(deck, slide);
      const master = surfaceMaster(deck, slide);
      const layoutPrompt = (el: SlideElement) => {
        if (!options.showPlaceholders || !el.placeholder?.sourceId || el.type !== "shape" || el.text?.paragraphs.some(hasText))
          return undefined;
        const from = isSlide(slide) ? source?.elements.find(({ id }) => id === el.placeholder!.sourceId) : undefined;
        return (from?.type === "shape" && from.text && promptText(from.text)) || undefined;
      };
      const ctx: Context = {
        ...textContext(doc, deck, units, { theme, fontMetrics: options.fontMetrics, resolveAssetUrl: options.resolveAssetUrl }),
        viewId,
        customInstances,
        deck,
        options,
        labels,
        imageUrl: (id, embedded) => {
          const asset = deck.assets.find((a) => a.id === id);
          return asset && options.resolveAssetUrl?.(asset, embedded);
        },
        alignmentQueue: [],
        design: !isSlide(slide),
        layoutPrompt,
      };
      const unchangedCondition =
        condition &&
        sameJson(condition.theme, theme) &&
        sameJson(condition.size, deck.slideSize) &&
        sameJson(condition.assets, deck.assets) &&
        condition.strictFirstAndLastChars === (deck.strictFirstAndLastChars ?? true);
      if (
        unchangedCondition &&
        condition?.numbering === !!deck.pageNumbering?.enabled &&
        condition?.master === master &&
        condition?.source === source &&
        previousSlide === slide &&
        (!refreshCustom || customInstances.size === 0)
      )
        return;
      const elementsBefore = previousSlide && previousElements;
      const shown = shownElements(deck, slide);
      previousSlide = slide;
      previousElements = shown;
      previousDeck = deck;
      // テーマ・寸法・アセット・禁則が変わると全要素の見た目が変わりうるので、描いた要素を使い回さない。
      if (!unchangedCondition) nodes = new Map();
      condition = {
        theme,
        size: deck.slideSize,
        assets: deck.assets,
        numbering: !!deck.pageNumbering?.enabled,
        strictFirstAndLastChars: deck.strictFirstAndLastChars ?? true,
        ...(master ? { master } : {}),
        ...(source ? { source } : {}),
      };
      if (root.dataset.slideId !== slide.id) root.dataset.slideId = slide.id;
      Object.assign(root.style, {
        position: "relative",
        width: `${width}px`,
        height: `${units.px(deck.slideSize.cy)}px`,
        overflow: options.showOutsideSlide ? "visible" : "hidden",
        background: cssFill(slide.background, theme, width, units.px(deck.slideSize.cy), units.px(EMU_PER_PX), ctx.imageUrl, (id) =>
          deck.assets.find((asset) => asset.id === id),
        ),
      } satisfies Partial<CSSStyleDeclaration>);
      const common = masterGraphics(deck, slide).filter((el) => isElementVisible(deck, slide, el));
      const commonIds = new Set(common.map((el) => el.id));
      // Typing changes one element on a large slide. When the slide keeps the same elements in the same order, draw
      // only the elements whose objects changed. Otherwise compare every element and restore the order below.
      const changed = (() => {
        if (!unchangedCondition || !elementsBefore) return undefined;
        const commonBefore = previousCommon;
        if (
          !commonBefore ||
          commonBefore.length !== common.length ||
          common.some((el, i) => el !== commonBefore[i] || (refreshCustom && containsCustom(el)))
        )
          return undefined;
        if (elementsBefore.length !== shown.length) return undefined;
        const out: SlideElement[] = [];
        for (const [i, el] of shown.entries()) {
          const samePrompt = nodes.get(el.id)?.prompt === layoutPrompt(el);
          if (el === elementsBefore[i] && samePrompt && !(refreshCustom && containsCustom(el))) continue;
          if (el.id !== elementsBefore[i]!.id || !nodes.has(el.id)) return undefined;
          out.push(el);
        }
        return out;
      })();
      previousCommon = common;
      const elements = changed ?? [...common, ...shown];
      const next = new Map<string, Drawn>();
      const rendered: { el: SlideElement; previous: Drawn | undefined }[] = [];
      for (const el of elements) {
        const drawn = nodes.get(el.id);
        // A graphic of a master takes no pointer on a slide, but does on the master itself.
        const previous = drawn && commonIds.has(el.id) === "masterGraphic" in drawn.node.dataset ? drawn : undefined;
        const prompt = layoutPrompt(el);
        const samePrompt = previous?.prompt === prompt;
        let node: HTMLElement;
        if (previous && samePrompt && !(refreshCustom && containsCustom(el)) && sameJson(previous.element, el)) node = previous.node;
        else if (previous && samePrompt && !containsCustom(el) && positionOnly(previous.element, el)) {
          node = previous.node;
          node.style.left = `${units.px(el.frame.x)}px`;
          node.style.top = `${units.px(el.frame.y)}px`;
        } else {
          node = renderElement(el, { x: 0, y: 0 }, ctx);
          rendered.push({ el, previous });
        }
        if (commonIds.has(el.id)) {
          node.dataset.masterGraphic = "true";
          node.style.pointerEvents = "none";
        }
        next.set(el.id, { element: el, node, prompt });
      }
      // 描き直した全要素の段落を1回の計測で揃える。段落ごとに測るとレイアウトの計算が段落の数だけ走る。
      alignParagraphs(ctx.alignmentQueue!);
      for (const { el, previous } of rendered) {
        let node = next.get(el.id)!.node;
        // 入力中のホストを外すとフォーカス復元が文書全体のレイアウトを強制する。本文だけを差し替える。
        const editing = previous?.node.querySelector<HTMLElement>(':scope > .cx-text[contenteditable="true"]');
        const text = node.querySelector<HTMLElement>(":scope > .cx-text");
        if (editing && text && previous && el.type === "shape") {
          editing.style.cssText = text.style.cssText;
          for (const attr of [...editing.attributes])
            if (attr.name.startsWith("data-") && attr.name !== "data-composing") editing.removeAttribute(attr.name);
          for (const attr of [...text.attributes]) if (attr.name.startsWith("data-")) editing.setAttribute(attr.name, attr.value);
          editing.replaceChildren(...text.childNodes);
          previous.node.style.cssText = node.style.cssText;
          // Keep the shape's other parts when typing leaves them unchanged. Replacing an absolutely positioned
          // part relays out every element on the slide.
          const fresh = [...node.children];
          const kept = [...previous.node.children];
          const split = (children: Element[], host: Element) => [
            children.slice(0, children.indexOf(host)),
            children.slice(children.indexOf(host) + 1),
          ];
          const same = (a: Element[], b: Element[]) => a.length === b.length && a.every((child, i) => child.isEqualNode(b[i]!));
          const [freshBefore, freshAfter] = split(fresh, text);
          const [keptBefore, keptAfter] = split(kept, editing);
          if (!same(keptBefore!, freshBefore!) || !same(keptAfter!, freshAfter!)) {
            for (const child of kept) if (child !== editing) child.remove();
            previous.node.append(...freshAfter!);
            editing.before(...freshBefore!);
          }
          node = previous.node;
          if (commonIds.has(el.id)) {
            node.dataset.masterGraphic = "true";
            node.style.pointerEvents = "none";
          }
          next.set(el.id, { ...next.get(el.id)!, node });
        }
      }
      if (changed) {
        // The order and the other elements are unchanged, so put each redrawn element where its old node was. Record the
        // new nodes only after the DOM holds them, so that a failure part way leaves the old nodes to compare against.
        for (const { el, previous } of rendered) {
          const { node } = next.get(el.id)!;
          if (previous && node !== previous.node) previous.node.replaceWith(node);
        }
        for (const [id, entry] of next) nodes.set(id, entry);
        disposeDetachedCustom();
        return;
      }
      // 本文だけを編集したときは、子の順序を一度辿れば足りる。削除済みの兄弟を先に外し、編集中のノードを移動させない。
      let retained: Set<Element> | undefined;
      let current = root.firstElementChild;
      for (const { node } of next.values()) {
        if (current && current !== node) {
          retained ??= new Set(Array.from(next.values(), (entry) => entry.node));
          while (current && !retained.has(current)) {
            const stale: Element = current;
            current = stale.nextElementSibling;
            stale.remove();
          }
        }
        if (current !== node) root.insertBefore(node, current);
        current = node.nextElementSibling;
      }
      while (current) {
        const stale: Element = current;
        current = stale.nextElementSibling;
        stale.remove();
      }
      nodes = next;
      disposeDetachedCustom();
    },
    dispose() {
      if (disposed) return;
      disposed = true;
      clear();
    },
    invalidate(elementId) {
      previousSlide = undefined;
      if (elementId === undefined) nodes = new Map();
      else for (const [id, { element }] of nodes) if (containsId(element, elementId)) nodes.delete(id);
    },
  };
}

/** 移動で本文・画像を作り直すと再計測と再描画が発生する。寸法と内容が同じなら座標だけを更新する。 */
function positionOnly(a: SlideElement, b: SlideElement): boolean {
  if (a.type === "group" || b.type === "group") return false;
  const { x: _ax, y: _ay, ...af } = a.frame;
  const { x: _bx, y: _by, ...bf } = b.frame;
  const { frame: _a, ...ac } = a;
  const { frame: _b, ...bc } = b;
  return sameJson(af, bf) && sameJson(ac, bc);
}

function containsCustom(el: SlideElement): boolean {
  return el.type === "custom" || (el.type === "group" && el.children.some(containsCustom));
}

function containsId(el: SlideElement, id: string): boolean {
  return el.id === id || (el.type === "group" && el.children.some((c) => containsId(c, id)));
}

function renderElement(el: SlideElement, origin: { x: number; y: number }, ctx: Context): HTMLElement {
  const { doc, units } = ctx;
  const box = localBounds(el);
  const { rot, flipH, flipV } = el.frame;

  const wrapper = doc.createElement("div");
  wrapper.className = "cx-element";
  wrapper.dataset.elementId = el.id;
  wrapper.dataset.type = el.type;
  if (el.type === "custom") wrapper.dataset.extension = el.extension;
  Object.assign(wrapper.style, {
    position: "absolute",
    left: `${units.px(box.x - origin.x)}px`,
    top: `${units.px(box.y - origin.y)}px`,
    width: `${units.px(box.cx)}px`,
    height: `${units.px(box.cy)}px`,
    transform: transform(rot, flipH, flipV),
    transformOrigin: "50% 50%",
  } satisfies Partial<CSSStyleDeclaration>);

  if ((el.type === "shape" || el.type === "image") && el.shadow) {
    const shadow = el.shadow;
    const angle = (((shadow.angle - (shadow.rotateWithShape ? 0 : rot)) / 60000) * Math.PI) / 180;
    const dx = units.px(shadow.distance) * Math.cos(angle) * (!shadow.rotateWithShape && flipH ? -1 : 1);
    const dy = units.px(shadow.distance) * Math.sin(angle) * (!shadow.rotateWithShape && flipV ? -1 : 1);
    wrapper.style.filter = `drop-shadow(${dx}px ${dy}px ${units.px(shadow.blurRadius) / 3}px ${cssColor(shadow.color, ctx.theme)})`;
  }
  switch (el.type) {
    case "custom": {
      const definition = ctx.options.customRenderers?.get(el.extension);
      let old = ctx.customInstances.get(el.id);
      try {
        if (!definition || definition.version !== el.dataVersion)
          throw new OperationError("missing-renderer", `No renderer is registered for this version: ${el.extension}@${el.dataVersion}`);
        const interactive =
          typeof ctx.options.customInteractive === "function"
            ? ctx.options.customInteractive(el.id)
            : ctx.options.customInteractive === true;
        const context = {
          document: doc,
          deck: ctx.deck,
          theme: ctx.theme,
          scale: units.px(1),
          viewId: ctx.viewId,
          interactive,
          reportError: (error: unknown) => reportCustomError(ctx.options, el.id, error),
          reportWarning: (message: string) => reportCustomWarning(ctx.options, el.id, message),
        };
        if (old && (old.extension !== el.extension || old.version !== el.dataVersion)) {
          const previous = old.instance;
          ctx.customInstances.delete(el.id);
          old = undefined;
          previous.dispose();
        }
        if (old) old.instance.update(el, context);
        else {
          old = { extension: el.extension, version: el.dataVersion, instance: definition.create(el, context) };
          ctx.customInstances.set(el.id, old);
        }
        old.instance.element.style.pointerEvents = interactive ? "auto" : "none";
        old.instance.element.inert = !interactive;
        wrapper.dataset.customInteractive = String(interactive);
        wrapper.append(old.instance.element);
        const slots = definition.textSlotRects?.(el) ?? {};
        for (const [name, body] of Object.entries(el.textSlots ?? {})) {
          const rect = slots[name];
          if (!rect || ![rect.x, rect.y, rect.cx, rect.cy].every(Number.isSafeInteger) || rect.cx < 0 || rect.cy < 0)
            throw new OperationError("extension-data", `The named text slot frame is missing or invalid: ${name}`);
          const text = renderTextBody(body, ctx, units.px(rect.cx), units.px(rect.cy));
          text.dataset.textSlot = name;
          Object.assign(text.style, {
            left: `${units.px(rect.x)}px`,
            top: `${units.px(rect.y)}px`,
            width: `${units.px(rect.cx)}px`,
            height: `${units.px(rect.cy)}px`,
            right: "auto",
            bottom: "auto",
          });
          if (flipH !== flipV) text.style.transform = "scaleX(-1)";
          wrapper.append(text);
        }
      } catch (error) {
        if (old) {
          try {
            old.instance.dispose();
          } catch (disposeError) {
            reportCustomError(ctx.options, el.id, disposeError);
          } finally {
            ctx.customInstances.delete(el.id);
          }
        }
        wrapper.dataset.customDiagnostic = String(error);
        wrapper.textContent = ctx.labels.unsupportedElement(el.extension);
        wrapper.style.border = "1px dashed #888";
        reportCustomError(ctx.options, el.id, error);
      }
      break;
    }
    case "shape":
      if (isLineGeometry(el.geometry) && !el.text) wrapper.style.pointerEvents = "none";
      wrapper.append(renderGeometry(el, units, ctx));
      if (el.text) {
        const rect = shapeTextRect(el);
        const text = renderTextBody(currentDateBody(el, ctx.options), ctx, units.px(rect.cx), units.px(rect.cy));
        Object.assign(text.style, {
          left: `${units.px(rect.x)}px`,
          top: `${units.px(rect.y)}px`,
          right: "auto",
          bottom: "auto",
          width: `${units.px(rect.cx)}px`,
          height: `${units.px(rect.cy)}px`,
        });
        // PowerPointは左右反転でも文字を鏡像にせず、上下反転では文字を180度回す。
        // 外側の反転を打ち消して、その見え方にそろえる。
        if (flipH !== flipV) text.style.transform = "scaleX(-1)";
        wrapper.append(text);
        const { paragraphs } = el.text;
        const missing = ctx.design ? !paragraphs.every(hasText) : !paragraphs.some(hasText);
        if (ctx.options.showPlaceholders && el.placeholder && !el.pageNumber && missing) {
          const { kind } = el.placeholder;
          const lines = ctx.layoutPrompt(el)?.split("\n");
          const label = (p: Paragraph, index: number) => (index ? ctx.labels.placeholderLevel(p.level) : ctx.labels.placeholder(kind));
          const filled = (p: Paragraph, text: string): Paragraph => ({ ...p, inlines: [{ type: "text", text, style: p.endStyle }] });
          const prompt = renderTextBody(
            {
              ...el.text,
              paragraphs: lines
                ? lines.map((line) => filled(paragraphs[0]!, line))
                : paragraphs.map((p, index) => (hasText(p) ? p : filled(p, label(p, index)))),
            },
            ctx,
            units.px(rect.cx),
          );
          // What the placeholder holds itself shows once. Here it only keeps its room.
          for (const [index, p] of paragraphs.entries())
            if (hasText(p)) prompt.querySelector<HTMLElement>(`:scope > [data-paragraph="${index}"]`)!.style.visibility = "hidden";
          prompt.className = "cx-placeholder-prompt";
          prompt.setAttribute("aria-hidden", "true");
          for (const key of ["left", "top", "right", "bottom", "width", "height", "transform"] as const)
            prompt.style[key] = text.style[key];
          prompt.style.pointerEvents = "none";
          prompt.style.opacity = "0.5";
          prompt.style.outline = "1px dashed #8888";
          wrapper.append(prompt);
        }
      }
      break;
    case "image":
      wrapper.append(renderImage(el, units, ctx));
      break;
    case "table": {
      const borders: SVGSVGElement[] = [];
      const painted = new Map<string, [number, number][]>();
      for (const cell of el.cells) {
        const bounds = tableCellFrame(el, cell);
        const node = doc.createElement("div");
        node.className = "cx-cell";
        node.dataset.cellId = cell.id;
        const w = units.px(bounds.cx),
          h = units.px(bounds.cy);
        Object.assign(node.style, {
          position: "absolute",
          left: `${units.px(bounds.x)}px`,
          top: `${units.px(bounds.y)}px`,
          width: `${w}px`,
          height: `${h}px`,
          background: cssFill(cell.fill, ctx.theme, w, h, ctx.units.px(EMU_PER_PX), ctx.imageUrl, (id) =>
            ctx.deck.assets.find((asset) => asset.id === id),
          ),
        });
        const svg = createSvg(doc, w, h);
        svg.style.pointerEvents = "none";
        svg.style.left = `${units.px(bounds.x)}px`;
        svg.style.top = `${units.px(bounds.y)}px`;
        for (const [side, coordinates] of Object.entries({
          left: [0, 0, 0, h],
          top: [0, 0, w, 0],
          right: [w, 0, w, h],
          bottom: [0, h, w, h],
        })) {
          const border = cell.borders[side as keyof typeof cell.borders];
          if (border.kind === "none") continue;
          const [x1, y1, x2, y2] = coordinates;
          const vertical = side === "left" || side === "right";
          const origin = vertical ? bounds.y : bounds.x;
          const start = origin,
            end = origin + (vertical ? bounds.cy : bounds.cx);
          const position = vertical ? bounds.x + (side === "right" ? bounds.cx : 0) : bounds.y + (side === "bottom" ? bounds.cy : 0);
          const color = cssColor(border.color, ctx.theme);
          const key = JSON.stringify([vertical, position, color, border.width, border.dash]);
          const previous = painted.get(key) ?? [];
          // 隣接セル・結合セルが共有する同じ罫線は一度だけ塗る。二重描画は半透明色だけでなく
          // 1px罫線の縁も濃くする。比較は整数EMUで行い、部分的な重なりも除く。
          let segments: [number, number][] = [[start, end]];
          for (const [a, b] of previous)
            segments = segments.flatMap(([c, d]) => {
              if (b <= c || a >= d) return [[c, d]];
              return [...(c < a ? [[c, a] as [number, number]] : []), ...(b < d ? [[b, d] as [number, number]] : [])];
            });
          const union = [...previous, [start, end] as [number, number]].sort((a, b) => a[0] - b[0]);
          const merged: [number, number][] = [];
          for (const interval of union) {
            const last = merged.at(-1);
            if (last && last[1] >= interval[0]) last[1] = Math.max(last[1], interval[1]);
            else merged.push([...interval]);
          }
          painted.set(key, merged);
          for (const [a, b] of segments) {
            const line = svgEl(doc, "line", {
              x1: vertical ? x1! : units.px(a - origin),
              y1: vertical ? units.px(a - origin) : y1!,
              x2: vertical ? x2! : units.px(b - origin),
              y2: vertical ? units.px(b - origin) : y2!,
              stroke: color,
              "stroke-width": units.px(border.width),
            });
            const dash = dashLengths(border.dash, units.px(border.width));
            if (dash.length) line.setAttribute("stroke-dasharray", dash.join(" "));
            svg.append(line);
          }
        }
        node.append(renderTextBody(cell.text, ctx, w, h));
        borders.push(svg);
        wrapper.append(node);
      }
      // 後続セルの背景で罫線の半分を隠さないよう、罫線は全セルの上に描く。
      wrapper.append(...borders);
      break;
    }
    case "group": {
      const textIds = el.binding && ctx.options.diagramTextIds?.(el);
      // 子は、グループを回転する前のスライド上の座標で持つ。
      for (const child of el.children)
        wrapper.append(
          renderElement(
            child,
            { x: box.x, y: box.y },
            {
              ...ctx,
              diagramText: textIds?.has(child.id) ?? false,
            },
          ),
        );
      break;
    }
  }
  return wrapper;
}

/** Render automatic date fields using the current date while keeping stored document text for PPTX fallback. */
function currentDateBody(el: ShapeElement, options: RenderOptions): TextBody {
  const body = el.text!;
  const first = body.paragraphs[0];
  if (!first) return body;
  const style = first.inlines.find((inline) => inline.type === "text")?.style ?? first.endStyle;
  const text = el.dateField && dateFieldText(el.dateField.type, options.now?.() ?? new Date(), style.lang);
  return text ? { ...body, paragraphs: [{ ...first, inlines: [{ type: "text", text, style }] }] } : body;
}

function transform(rot: number, flipH: boolean, flipV: boolean): string {
  const parts: string[] = [];
  if (rot) parts.push(`rotate(${rot / 60000}deg)`);
  if (flipH || flipV) parts.push(`scale(${flipH ? -1 : 1}, ${flipV ? -1 : 1})`);
  return parts.join(" ") || "none";
}

// ---------------------------------------------------------------------------
// 図形

function svgEl<K extends keyof SVGElementTagNameMap>(
  doc: Document,
  tag: K,
  attrs: Record<string, string | number>,
): SVGElementTagNameMap[K] {
  const el = doc.createElementNS(SVG_NS, tag);
  for (const [k, v] of Object.entries(attrs)) el.setAttribute(k, String(v));
  return el;
}

function createSvg(doc: Document, w: number, h: number): SVGSVGElement {
  // 水平・垂直の線は幅か高さが 0 になる。大きさ 0 の SVG は描かれないため、最低 1px にする。
  const svg = svgEl(doc, "svg", { width: Math.max(w, 1), height: Math.max(h, 1) });
  Object.assign(svg.style, { position: "absolute", left: "0", top: "0", overflow: "visible" });
  return svg;
}

function renderGeometry(el: ShapeElement, units: Units, ctx: Context): SVGSVGElement {
  const { doc, theme } = ctx;
  const w = units.px(el.frame.cx);
  const h = units.px(el.frame.cy);
  const svg = createSvg(doc, w, h);
  const outline = shapeOutline(el, w, h);
  const singleFillPath = outline.paths.filter((path) => path.fill !== "none").length === 1;
  for (const [index, path] of outline.paths.entries()) {
    if (path.fill === "none" && (!path.stroke || el.line.kind === "none")) continue;
    if (!path.stroke && (el.fill.kind === "none" || isLineGeometry(el.geometry))) continue;
    const shape = svgEl(doc, "path", {
      d: path.d,
    });
    if (el.fill.kind === "none" || path.fill === "none" || isLineGeometry(el.geometry)) shape.setAttribute("fill", "none");
    else {
      const shade =
        path.fill === "darken"
          ? 60000
          : path.fill === "darkenLess"
            ? 80000
            : path.fill === "lighten"
              ? 60000
              : path.fill === "lightenLess"
                ? 80000
                : undefined;
      const shadeColor = (color: Color): Color =>
        shade === undefined
          ? color
          : {
              kind: "rgb",
              // 図形の面のfill修飾はsRGBの成分を混ぜる。色要素のtint/shade（光量）とは異なる。
              value: resolveColor(color, theme).replace(/../g, (hex) =>
                Math.round((parseInt(hex, 16) * shade) / 100000 + (path.fill.startsWith("darken") ? 0 : 255 * (1 - shade / 100000)))
                  .toString(16)
                  .padStart(2, "0")
                  .toUpperCase(),
              ),
              ...(color.alpha !== undefined ? { alpha: color.alpha } : {}),
            };
      if (el.fill.kind === "image") {
        const fill = el.fill;
        const id = `${ctx.viewId}-${el.id}-image-${index}`;
        const url = ctx.imageUrl(el.fill.assetId);
        const asset = ctx.deck.assets.find((asset) => asset.id === fill.assetId);
        const tile = imageFillTile(el.fill, url ?? "", asset ?? { pixelWidth: 1, pixelHeight: 1 }, w, h, units.px(EMU_PER_PX));
        const pattern = svgEl(doc, "pattern", {
          id,
          patternUnits: "userSpaceOnUse",
          x: tile.x,
          y: tile.y,
          width: tile.width,
          height: tile.height,
        });
        if (url) pattern.innerHTML = tile.svg;
        else pattern.append(svgEl(doc, "rect", { width: w, height: h, fill: "#ddd" }));
        const defs = svgEl(doc, "defs", {});
        defs.append(pattern);
        svg.append(defs);
        shape.setAttribute("fill", `url(#${id})`);
      } else if (el.fill.kind === "pattern") {
        const id = `${ctx.viewId}-${el.id}-pattern-${index}`;
        const size = units.px(EMU_PER_PX) * 8;
        const pattern = svgEl(doc, "pattern", { id, patternUnits: "userSpaceOnUse", width: size, height: size });
        pattern.append(svgEl(doc, "rect", { width: size, height: size, fill: cssColor(shadeColor(el.fill.background), theme) }));
        const group = svgEl(doc, "g", { fill: cssColor(shadeColor(el.fill.foreground), theme), "shape-rendering": "crispEdges" });
        for (const { x, y, opacity } of patternCells(el.fill.preset))
          group.append(
            svgEl(doc, "rect", { x: (x * size) / 8, y: (y * size) / 8, width: size / 8, height: size / 8, "fill-opacity": opacity }),
          );
        pattern.append(group);
        const defs = svgEl(doc, "defs", {});
        defs.append(pattern);
        svg.append(defs);
        shape.setAttribute("fill", `url(#${id})`);
      } else if (el.fill.kind === "gradient" && hasGradientTile(el.fill)) {
        const id = `${ctx.viewId}-${el.id}-gradient-${index}`;
        const tile = gradientFillTile(
          { ...el.fill, stops: el.fill.stops.map((stop) => ({ ...stop, color: shadeColor(stop.color) })) },
          theme,
          w,
          h,
          id,
          singleFillPath ? (tw, th) => shapeOutline(el, tw, th).paths[index]!.d : undefined,
        );
        const pattern = svgEl(doc, "pattern", {
          id,
          patternUnits: "userSpaceOnUse",
          x: tile.x,
          y: tile.y,
          width: tile.width,
          height: tile.height,
        });
        pattern.append(
          svgEl(doc, "image", { href: `data:image/svg+xml,${encodeURIComponent(tile.svg)}`, width: tile.width, height: tile.height }),
        );
        const defs = svgEl(doc, "defs", {});
        defs.append(pattern);
        svg.append(defs);
        shape.setAttribute("fill", `url(#${id})`);
      } else if (el.fill.kind === "gradient" && el.fill.path) {
        const mesh = pathGradientMarkup(
          { ...el.fill, stops: el.fill.stops.map((stop) => ({ ...stop, color: shadeColor(stop.color) })) },
          theme,
          w,
          h,
          singleFillPath ? path.d : undefined,
        );
        if (mesh !== undefined) {
          const id = `${ctx.viewId}-${el.id}-gradient-${index}`;
          const pattern = svgEl(doc, "pattern", { id, patternUnits: "userSpaceOnUse", width: w, height: h });
          pattern.innerHTML = mesh;
          const defs = svgEl(doc, "defs", {});
          defs.append(pattern);
          svg.append(defs);
          shape.setAttribute("fill", `url(#${id})`);
        } else {
          const { cx, cy, fx, fy, radius } = pathGradientGeometry(el.fill.path, w, h);
          const id = `${ctx.viewId}-${el.id}-gradient-${index}`;
          const gradient = svgEl(doc, "radialGradient", {
            id,
            gradientUnits: "userSpaceOnUse",
            "color-interpolation": "sRGB",
            cx,
            cy,
            fx,
            fy,
            r: radius,
          });
          for (const stop of gradientStops(
            el.fill.stops.map((stop) => ({ ...stop, color: shadeColor(stop.color) })),
            theme,
            "path",
          )) {
            const color = stop.color;
            gradient.append(
              svgEl(doc, "stop", {
                offset: stop.position / 100000,
                "stop-color": `#${resolveColor(color, theme)}`,
                "stop-opacity": (color.alpha ?? 100000) / 100000,
              }),
            );
          }
          const defs = svgEl(doc, "defs", {});
          defs.append(gradient);
          svg.append(defs);
          shape.setAttribute("fill", `url(#${id})`);
        }
      } else if (el.fill.kind === "gradient") {
        const direction = gradientDirection(el.fill, w, h);
        const extent = Math.abs(w * direction.x) + Math.abs(h * direction.y);
        const dx = (direction.x * extent) / 2,
          dy = (direction.y * extent) / 2;
        const id = `${ctx.viewId}-${el.id}-gradient-${index}`;
        const gradient = svgEl(doc, "linearGradient", {
          id,
          gradientUnits: "userSpaceOnUse",
          "color-interpolation": "sRGB",
          x1: w / 2 - dx,
          y1: h / 2 - dy,
          x2: w / 2 + dx,
          y2: h / 2 + dy,
        });
        for (const stop of gradientStops(
          el.fill.stops.map((stop) => ({ ...stop, color: shadeColor(stop.color) })),
          theme,
        )) {
          const color = stop.color;
          gradient.append(
            svgEl(doc, "stop", {
              offset: stop.position / 100000,
              "stop-color": `#${resolveColor(color, theme)}`,
              "stop-opacity": (color.alpha ?? 100000) / 100000,
            }),
          );
        }
        const defs = svgEl(doc, "defs", {});
        defs.append(gradient);
        svg.append(defs);
        shape.setAttribute("fill", `url(#${id})`);
      } else shape.setAttribute("fill", cssColor(shadeColor(el.fill.color), theme));
    }
    applyLine(shape, svg, path.stroke ? el.line : { kind: "none" }, `${el.id}-${index}`, units, ctx, !/[zZ]\s*$/.test(path.d));
    if (isLineGeometry(el.geometry)) {
      shape.style.pointerEvents = "stroke";
      // 編集時だけ線の周囲をつかみやすくする。矩形の空白は背後の要素へ渡す。
      if (ctx.options.showOutsideSlide && path.stroke) {
        const hit = svgEl(doc, "path", { d: path.d, fill: "none", stroke: "transparent", "stroke-width": 10 });
        hit.style.pointerEvents = "stroke";
        svg.append(hit);
      }
    }
    svg.append(shape);
  }
  return svg;
}

/** 軸線だけをマスクし、元の経路は塗りと線端の位置・方向に使う。 */
function maskLineShaft(shape: SVGElement, svg: SVGSVGElement, width: number, id: string): SVGPathElement {
  const doc = shape.ownerDocument;
  const mask = svgEl(doc, "mask", { id, x: "-25%", y: "-25%", width: "150%", height: "150%" });
  const path = svgEl(doc, "path", { d: shape.getAttribute("d")!, fill: "none", stroke: "white", "stroke-width": width * 3 });
  mask.append(path);
  const shaft = shape.cloneNode(false) as SVGElement;
  shaft.removeAttribute("marker-start");
  shaft.setAttribute("fill", "none");
  const group = svgEl(doc, "g", { mask: `url(#${id})`, "pointer-events": "none" });
  // 水平・垂直線でもマスクの境界枠に面積を持たせる。
  group.append(svgEl(doc, "rect", { x: -width, y: -width, width: width * 2, height: width * 2, fill: "none" }), shaft);
  if (shape.getAttribute("fill") !== "none") {
    const fill = shape.cloneNode(false) as SVGElement;
    fill.setAttribute("stroke", "none");
    fill.removeAttribute("marker-start");
    svg.append(fill);
    shape.setAttribute("fill", "none");
  }
  svg.append(mask, group);
  shape.setAttribute("stroke", "transparent");
  return path;
}

function applyLine(shape: SVGElement, svg: SVGSVGElement, line: Line, id: string, units: Units, ctx: Context, openPath = false): void {
  if (line.kind === "none") {
    shape.setAttribute("stroke", "none");
    return;
  }
  const width = Math.max(units.px(line.width), 0.5);
  shape.setAttribute("stroke", cssColor(line.color, ctx.theme));
  shape.setAttribute("stroke-width", String(width));
  const dash = dashLengths(line.dash, width);
  if (dash.length) shape.setAttribute("stroke-dasharray", dash.join(" "));
  // 閉じた輪郭に始点・終点の矢印を描かない。
  if (!openPath) return;
  const color = cssColor(line.color, ctx.theme);
  // PowerPointの直接PNGでは、細い線の三角の幅は1280px出力で約5・8・13px（線幅2pt相当が下限）。
  const base = Math.max(units.px(line.width), units.centiPoint(200));
  let shaftMask: SVGPathElement | undefined;
  for (const [end, attr] of [
    [line.headEnd, "marker-start"],
    [line.tailEnd, "marker-end"],
  ] as const) {
    const drawn = lineEndShape(end, width, base);
    if (!drawn) continue;
    const { length, height, cut } = drawn;
    const markerId = `${ctx.viewId}-${id}-${attr}`;
    const marker = svgEl(ctx.doc, "marker", {
      id: markerId,
      viewBox: "0 0 10 10",
      preserveAspectRatio: "none",
      refX: drawn.tip,
      refY: 5,
      markerUnits: "userSpaceOnUse",
      markerWidth: length,
      markerHeight: height,
      orient: "auto-start-reverse",
    });
    marker.append(svgEl(ctx.doc, "path", { d: drawn.d, fill: color }));
    svg.append(marker);
    if (cut) {
      // 軸線の平らな端が矢先の斜辺からはみ出す分だけ隠す。破線と曲線は元の経路をそのまま使う。
      shaftMask ??= maskLineShaft(shape, svg, width, `${ctx.viewId}-${id}-shaft`);
      const trim = svgEl(ctx.doc, "marker", {
        id: `${markerId}-trim`,
        markerUnits: "userSpaceOnUse",
        markerWidth: cut + width,
        markerHeight: width * 3,
        refX: cut,
        refY: width * 1.5,
        orient: "auto-start-reverse",
      });
      trim.append(svgEl(ctx.doc, "rect", { width: cut + width, height: width * 3, fill: "black" }));
      svg.append(trim);
      shaftMask.setAttribute(attr, `url(#${trim.id})`);
    }
    shape.setAttribute(attr, `url(#${markerId})`);
  }
}

// ---------------------------------------------------------------------------
// 画像

function renderImage(el: ImageElement, units: Units, ctx: Context): HTMLElement {
  const { doc } = ctx;
  const w = units.px(el.frame.cx);
  const h = units.px(el.frame.cy);
  const box = doc.createElement("div");
  Object.assign(box.style, { position: "absolute", inset: "0", overflow: "hidden" });
  // SVGが解決できないホストでは代替画像で描く。
  const url = (el.vectorAssetId && ctx.imageUrl(el.vectorAssetId)) || ctx.imageUrl(el.assetId);
  const outline =
    el.geometry && el.geometry !== "rect"
      ? presetOutline(el.geometry, w, h, el.adjustments ?? {})
          .paths.filter((path) => path.fill !== "none")
          .map((path) => path.d)
          .join(" ")
      : undefined;
  // 切り抜きは枠の座標のパスで行うので、枠の寸法が変わると要素ごと描き直される。
  if (outline) box.style.clipPath = `path("${outline}")`;
  if (url) {
    const c = el.crop;
    const usableW = 1 - (c.left + c.right) / 100000;
    const usableH = 1 - (c.top + c.bottom) / 100000;
    if (usableW > 0 && usableH > 0) {
      const fullW = w / usableW;
      const fullH = h / usableH;
      const img = doc.createElement("img");
      img.src = url;
      img.alt = el.description;
      img.draggable = false;
      Object.assign(img.style, {
        position: "absolute",
        left: `${(-c.left / 100000) * fullW}px`,
        top: `${(-c.top / 100000) * fullH}px`,
        width: `${fullW}px`,
        height: `${fullH}px`,
        // Prevent host CSS (e.g. VS Code webview) from shrinking the uncropped image to fit its frame.
        maxWidth: "none",
        maxHeight: "none",
        ...(el.alpha !== undefined && { opacity: String(el.alpha / 100000) }),
      } satisfies Partial<CSSStyleDeclaration>);
      box.append(img);
    }
  } else {
    box.style.background = "repeating-linear-gradient(45deg, #ddd 0 8px, #eee 8px 16px)";
  }
  if (el.line.kind !== "none") {
    const svg = createSvg(doc, w, h);
    const rect = outline
      ? svgEl(doc, "path", { d: outline, fill: "none" })
      : svgEl(doc, "rect", { x: 0, y: 0, width: w, height: h, fill: "none" });
    applyLine(rect, svg, el.line, el.id, units, ctx);
    svg.append(rect);
    const frame = doc.createElement("div");
    Object.assign(frame.style, { position: "absolute", inset: "0", overflow: "visible" });
    frame.append(svg);
    return wrap(doc, box, frame);
  }
  return box;
}

function wrap(doc: Document, ...children: HTMLElement[]): HTMLElement {
  const el = doc.createElement("div");
  Object.assign(el.style, { position: "absolute", inset: "0" });
  el.append(...children);
  return el;
}
