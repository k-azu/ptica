// ブラウザの中で動く部分。run.ts が esbuild でまとめ、Playwright のページに読み込む。

import { type Deck, Editor, type Operation } from "@ptica/extension-office/model";
import {
  createPrintDocument,
  deriveTextLayout,
  type FontMetrics,
  printDeck,
  refreshTextLayout,
  renderSlide,
} from "@ptica/renderer/adapter";
import { type MeasuredTextBox, measureTextLayout } from "@ptica/renderer/engine";
import * as pdfjs from "pdfjs-dist";
import { officeRenderOptions } from "../fixtures/office-render-options.ts";
import type { PdfTextItem } from "./compare.ts";

pdfjs.GlobalWorkerOptions.workerSrc = "/pdf.worker.mjs";

declare global {
  interface Window {
    ptica: typeof api;
  }
}

const api = {
  editDeck(deck: Deck, operations: Operation[], metrics: Record<string, FontMetrics>): Deck {
    const editor = new Editor(deck, {
      deriveOperations: (next, changes, previous) =>
        deriveTextLayout(next, changes, { document, previous, fontMetrics: (family) => metrics[family] }),
    });
    const result = editor.transact({ operations, origin: "user" });
    if (!result.ok) throw new Error(result.errors.map((error) => error.message).join(" / "));
    return editor.deck;
  },
  /**
   * スライドを1枚ずつ描いて、ページに縦に並べる。metrics はフォントファイルから読んだ寸法（environment.ts の fileFontMetrics）で、
   * 渡すと Windows のブラウザと同じ寸法で描く。省略するとブラウザが報告する寸法を使う。
   */
  async renderDeck(
    deck: Deck,
    imageUrls: Record<string, string>,
    width: number,
    metrics?: Record<string, FontMetrics>,
  ): Promise<MeasuredTextBox[][]> {
    document.body.replaceChildren();
    const fontMetrics = metrics ? (family: string) => metrics[family] : undefined;
    const slides = deck.slides.map((slide) => {
      const el = renderSlide(
        deck,
        slide,
        officeRenderOptions({
          width,
          resolveAssetUrl: (a) => imageUrls[a.id] ?? "",
          ...(fontMetrics ? { fontMetrics } : {}),
        }),
      ).element;
      document.body.append(el);
      return el;
    });
    // Web フォントの必要性をレイアウトで確定してから読み込み完了を待つ。
    document.body.getBoundingClientRect();
    await document.fonts.ready;
    await Promise.all([...document.images].map((img) => img.decode()));
    for (const slide of slides) refreshTextLayout(slide, fontMetrics ? { fontMetrics } : {});
    return slides.map(measureTextLayout);
  },

  /** 印刷用の文書（createPrintDocument）のHTML。画像はdata URLで渡す。 */
  printDocument(deck: Deck, imageUrls: Record<string, string>, includeHidden = false): Promise<string> {
    const options = { resolveAssetUrl: (a: { id: string }) => imageUrls[a.id] ?? "", includeHidden, title: "印刷の検証" };
    return createPrintDocument(deck, { ...options, ...officeRenderOptions(options) });
  },

  /** printDeck を呼び、印刷画面の代わりに呼ばれた回数と枠の中身を返す。印刷後の片付けも確かめる。 */
  async printDeck(deck: Deck): Promise<{ prints: number; pages: number; title: string; removed: boolean }> {
    let prints = 0,
      pages = 0,
      title = "",
      frame: HTMLIFrameElement | undefined;
    // 枠が読み込まれた時点で、印刷画面を開く代わりに中身を記録する。
    const observer = new MutationObserver(() => {
      const found = document.querySelector<HTMLIFrameElement>("iframe[data-ptica-print]");
      if (!found || found === frame) return;
      frame = found;
      found.addEventListener("load", () => {
        found.contentWindow!.print = () => {
          prints++;
          pages = found.contentDocument!.querySelectorAll(".ptica-print-page").length;
          title = found.contentDocument!.title;
        };
      });
    });
    observer.observe(document.body, { childList: true });
    try {
      await printDeck(deck, { title: "印刷の確認", ...officeRenderOptions() });
    } finally {
      observer.disconnect();
    }
    frame!.contentWindow!.dispatchEvent(new Event("afterprint"));
    return { prints, pages, title, removed: !frame!.isConnected };
  },

  /** PDF の各ページを幅 width の PNG（data URL）とテキストの位置に変換する。 */
  async renderPdf(
    data: number[] | string,
    width: number,
    inspectFonts = false,
  ): Promise<{ png: string; items: PdfTextItem[]; fonts: string[] }[]> {
    const bytes = typeof data === "string" ? Uint8Array.from(atob(data), (c) => c.charCodeAt(0)) : new Uint8Array(data);
    const pdf = await pdfjs.getDocument({ data: bytes, fontExtraProperties: inspectFonts }).promise;
    const pages = [];
    for (let n = 1; n <= pdf.numPages; n++) {
      const page = await pdf.getPage(n);
      const viewport = page.getViewport({ scale: width / page.getViewport({ scale: 1 }).width });
      const canvas = document.createElement("canvas");
      canvas.width = Math.round(viewport.width);
      canvas.height = Math.round(viewport.height);
      await page.render({ canvas, viewport }).promise;
      const content = await page.getTextContent();
      const items: PdfTextItem[] = [];
      const fonts = new Set<string>();
      for (const item of content.items) {
        // フォントの部分集合で空白だけが別の項目になる。捨てると本文から空白が欠落したように見える。
        if (!("str" in item) || item.str === "") continue;
        if (inspectFonts && item.str.trim()) {
          const name: string | undefined = page.commonObjs.get(item.fontName)?.name;
          if (!name) throw new Error("PDFの使用フォント名を取得できません");
          fonts.add(name.replace(/^[A-Z]{6}\+/u, ""));
        }
        const [a, b, c, d, e, f] = item.transform;
        const [x, y] = viewport.convertToViewportPoint(e, f);
        const [alongX, alongY] = viewport.convertToViewportPoint(e + a, f + b);
        const clockwiseDegrees = Math.round((Math.atan2(alongY! - y!, alongX! - x!) * 180) / Math.PI);
        const height = Math.hypot(c, d) * viewport.scale;
        items.push({
          text: item.str,
          x: x!,
          y: y!,
          width: item.width * viewport.scale,
          height,
          ...(clockwiseDegrees ? { clockwiseDegrees } : {}),
        });
      }
      pages.push({ png: canvas.toDataURL("image/png"), items, fonts: [...fonts].sort() });
    }
    return pages;
  },
};

window.ptica = api;
