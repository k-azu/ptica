// 印刷用の文書。ブラウザの印刷（PDFに保存）と、ホストのChromiumなどの印刷機能で同じHTMLを使う。
// 文字の組版はブラウザに任せ、画面と同じ描画をスタイルごと固定して並べる。
import { type Deck, OperationError } from "@ptica/core/app-api";
import { refreshTextLayout } from "./alignment.ts";
import { prepareStaticRender } from "./export.ts";
import { freezeExportStyles } from "./export-style.ts";
import { escapeHtml } from "./html.ts";
import { pdfLinkUri } from "./pdf-writer.ts";
import { type RenderOptions, renderSlide } from "./render.ts";
import { EMU_PER_PX } from "./units.ts";

export interface PrintDocumentOptions extends Omit<RenderOptions, "width"> {
  /** 発表で飛ばすスライドも含める。既定はPDF出力と同じく含めない。 */
  includeHidden?: boolean;
  /** 印刷用の文書の題名。PDFに保存するときの既定のファイル名に使われることがある。 */
  title?: string;
}

const PAGE_CLASS = "ptica-print-page";
const pageId = (index: number) => `ptica-print-page-${index + 1}`;

/**
 * 描画ではリンクを属性で持つので、印刷したPDFでも開けるよう<a>にした複製を返す。
 * 種類はPDF出力と同じく、閲覧ソフトで開けるもの（http・https・mailto）と、印刷するスライドに限る。
 */
function withLinks(node: HTMLElement, slideIds: readonly string[]): HTMLElement {
  const copy = node.cloneNode(true) as HTMLElement;
  for (const el of copy.querySelectorAll<HTMLElement>("[data-href], [data-slide-link]")) {
    const slide = slideIds.indexOf(el.dataset.slideLink ?? "");
    const href = el.dataset.href === undefined ? slide >= 0 && `#${pageId(slide)}` : pdfLinkUri(el.dataset.href);
    if (!href) continue;
    const link = copy.ownerDocument.createElement("a");
    for (const attribute of el.attributes) link.setAttribute(attribute.name, attribute.value);
    link.setAttribute("href", href);
    link.replaceChildren(...el.childNodes);
    el.replaceWith(link);
  }
  return copy;
}

/** Prevent closing a raw-text <style> element when serializing collected CSS into HTML. */
const escapeStyleCss = (css: string) => css.replace(/<\/style/giu, "<\\/style");

/**
 * スライドを1枚1ページに並べた、自己完結した印刷用のHTMLを返す。画像はdata URLで埋め込み、外部のCSSに依存しない。
 * フォントは名前で参照するので、印刷する環境に同じフォントが必要になる（PDFへの埋め込みは印刷する側に任せる）。
 * ブラウザの上でだけ動く（描画を一度文書に置いて、配置とスタイルを確定させるため）。ノートと編集用の入力案内は含めない。
 */
export async function createPrintDocument(deck: Deck, options: PrintDocumentOptions = {}): Promise<string> {
  const slideIds = deck.slides.filter((slide) => options.includeHidden || !slide.hidden).map((slide) => slide.id);
  if (!slideIds.length) throw new OperationError("not-found", "No slides to print.");
  const prepared = await prepareStaticRender(deck, options, slideIds);
  const doc = options.document ?? document;
  const width = deck.slideSize.cx / EMU_PER_PX,
    height = deck.slideSize.cy / EMU_PER_PX;
  await doc.fonts?.ready;
  const host = doc.createElement("div");
  // 画面の外で、印刷と同じ寸法で配置を確定させる。
  Object.assign(host.style, { position: "fixed", left: "-100000px", top: "0", pointerEvents: "none" });
  doc.body.append(host);
  const pages: string[] = [],
    styles: string[] = [];
  let lang: string | undefined;
  try {
    for (const [index, slideId] of slideIds.entries()) {
      const slide = prepared.deck.slides.find((s) => s.id === slideId)!;
      const errors: unknown[] = [];
      // 背景・図形・表の画像は<img>にならないので、アセットの参照時に集める。
      const images = new Map<string, HTMLImageElement>();
      const view = renderSlide(prepared.deck, slide, {
        ...prepared.options,
        width,
        document: doc,
        showOutsideSlide: false,
        showPlaceholders: false,
        resolveAssetUrl: (asset) => {
          const url = prepared.options.resolveAssetUrl?.(asset) ?? "";
          if (url && !images.has(url)) images.set(url, doc.createElement("img"));
          return url;
        },
        onCustomRenderError: (id, error) => {
          errors.push(error);
          options.onCustomRenderError?.(id, error);
        },
      });
      const node = view.element;
      host.append(node);
      try {
        if (errors.length) throw new OperationError("render-failed", `Cannot print custom elements: ${errors.map(String).join(" / ")}`);
        for (const img of node.querySelectorAll("img")) images.set(img.src, img);
        for (const [url, img] of images) {
          if (!/^data:image\/(png|jpeg|gif|svg\+xml);base64,/u.test(url))
            throw new OperationError("unsupported-media", "Printing requires images as PNG, JPEG, GIF, or SVG data URLs.");
          if (img.src !== url) img.src = url;
          await img.decode();
        }
        refreshTextLayout(node);
        const stylesheet = freezeExportStyles(node);
        lang ??= node.getAttribute("lang") ?? undefined;
        // 外部CSSを読めないときの固定方式は属性で範囲を決めるので、ページごとに区別する。
        if (node.hasAttribute("data-cx-export")) {
          node.setAttribute("data-cx-export", String(index));
          styles.push((stylesheet.textContent ?? "").replaceAll("[data-cx-export]", `[data-cx-export="${index}"]`));
        }
        pages.push(`<div class="${PAGE_CLASS}" id="${pageId(index)}">${withLinks(node, slideIds).outerHTML}</div>`);
      } finally {
        view.dispose();
        node.remove();
      }
    }
  } finally {
    host.remove();
  }
  // 1ページずつ改ページし、最後のページの後に空白のページを作らない。インラインブロックにすると、
  // スライドの外へはみ出した枠が次のページを押し出さない（pdf-print-checkで確認した並べ方）。
  const css =
    `@page{size:${width}px ${height}px;margin:0}` +
    "html,body{margin:0;padding:0;background:#fff}" +
    `.${PAGE_CLASS}{display:inline-block;vertical-align:top;position:relative;overflow:hidden;width:${width}px;height:${height}px;break-after:page}` +
    `.${PAGE_CLASS}:last-child{break-after:auto}` +
    // <a>の既定の色と下線を付けず、描画で決めた見た目のままにする。
    `.${PAGE_CLASS} a{color:inherit;text-decoration:inherit}` +
    "*{-webkit-print-color-adjust:exact;print-color-adjust:exact}" +
    styles.join("");
  return (
    `<!doctype html><html${lang ? ` lang="${escapeHtml(lang)}"` : ""}><head><meta charset="utf-8">` +
    `<title>${escapeHtml(options.title ?? "")}</title><style>${escapeStyleCss(css)}</style></head><body>${pages.join("")}</body></html>`
  );
}

/**
 * Load the printable HTML into a hidden iframe and invoke browser print. Call from a user gesture.
 * PDF bytes are not returned; hosts that need bytes use exportPdf.
 */
export async function printDeck(deck: Deck, options: PrintDocumentOptions = {}): Promise<void> {
  const html = await createPrintDocument(deck, options);
  const doc = options.document ?? document;
  doc.querySelector(`iframe[data-ptica-print]`)?.remove();
  const frame = doc.createElement("iframe");
  frame.dataset.pticaPrint = "";
  frame.setAttribute("aria-hidden", "true");
  frame.setAttribute("sandbox", "allow-same-origin allow-modals");
  frame.tabIndex = -1;
  // Some browsers refuse to print display:none iframes, so hide it with zero dimensions instead.
  Object.assign(frame.style, { position: "fixed", right: "0", bottom: "0", width: "0", height: "0", border: "0" });
  const loaded = new Promise<void>((resolve) => frame.addEventListener("load", () => resolve(), { once: true }));
  frame.srcdoc = html;
  doc.body.append(frame);
  try {
    await loaded;
    const win = frame.contentWindow;
    if (!win) throw new OperationError("render-failed", "Cannot access the print frame window.");
    await win.document.fonts?.ready;
    await Promise.all([...win.document.images].map((img) => img.decode()));
    // Some browsers return from print() before the dialog closes, so remove the frame on afterprint.
    win.addEventListener("afterprint", () => frame.remove(), { once: true });
    win.focus();
    win.print();
  } catch (error) {
    frame.remove();
    throw error;
  }
}
