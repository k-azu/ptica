import {
  clearTableCells,
  createFrame,
  createParagraph,
  createTextBody,
  createTextBox,
  createTextRun,
  type Editor,
  type ImageAsset,
  pasteTableTsv,
  type SlideElement,
  slideTheme,
  type TableElement,
} from "@ptica/core/engine";
import { renderElementsPng, renderSlidePng } from "@ptica/renderer/adapter";
import { parseClipboardHtml } from "@ptica/text-editor";
import type { CanvasInternals } from "./canvas-internals.ts";
import {
  type ClipboardContent,
  clipboardWithInternal,
  elementsClipboard,
  readInternalClipboard,
  setClipboardData,
  slidesClipboard,
  tableClipboard,
  textClipboardContent,
} from "./clipboard.ts";
import { basicDocumentCodec, type CanvasDocumentCodec } from "./document-codec.ts";
import { decodeElements, ELEMENT_CLIPBOARD, encodeElements } from "./element-clipboard.ts";
import { parseClipboardTable, pasteClipboardTable } from "./html-table-clipboard.ts";
import type { SlideCanvas } from "./slide-canvas.ts";
import { decodeSlides, encodeSlides, SLIDE_CLIPBOARD, SLIDE_CLIPBOARD_PREFIX } from "./slide-clipboard.ts";

/** コピーと貼り付けの操作。 */
export type CanvasClipboardApi = Pick<
  CanvasClipboard,
  "slideClipboard" | "elementClipboard" | "copySlides" | "pasteSlides" | "copySelection" | "copyImage" | "copyAsImage" | "pasteElements"
>;

/** 要素・スライド・画像のコピーと貼り付け。 */
export class CanvasClipboard {
  private readonly _h: CanvasInternals;
  private readonly _c: SlideCanvas;

  constructor(internals: CanvasInternals) {
    this._h = internals;
    this._c = internals.canvas;
  }

  private get documentCodec(): CanvasDocumentCodec {
    const codec = this._h.options.documentCodec;
    if (!codec) return basicDocumentCodec;
    const drawing = this._c.editor.drawing;
    if (!drawing) return codec;
    return {
      saveDocument: (deck, images, options) => codec.saveDocument(deck, images, options),
      loadDocument(bytes, maxBytes) {
        const { deck, images } = codec.loadDocument(bytes, maxBytes);
        return { deck: drawing.store(deck), images };
      },
    };
  }

  get slideClipboard(): string | null {
    return this._slideClipboard;
  }

  get elementClipboard(): string | null {
    return this._elementClipboard;
  }

  private _elementClipboard: string | null = null;
  private readonly _elementOrigins = new WeakMap<Editor, { text: string; slideId: string; cut: boolean }>();
  private _slideClipboard: string | null = null;
  private _slideClipboardTarget(event: ClipboardEvent): Element | null {
    const area = (node: Element | null) => node?.closest?.(".pg-thumb") ?? (node?.matches?.(".pg-slides") ? node : null);
    // VSCodeのexecCommandは残ったDOM選択へイベントを送るため、現在の一覧のフォーカスを優先する。
    return area(this._h.doc.activeElement) ?? area(event.target as Element | null);
  }
  copySlides(cut = false, event?: ClipboardEvent): void {
    if (this._h.options.designMode || this._c.previewId !== null || this._c.textEditing?.busy) return;
    const ids = this._c.selectedSlideIds();
    if (!ids.length) return;
    try {
      const text = encodeSlides(this._c.editor.deck, ids, this._c.images, this.documentCodec);
      const content = clipboardWithInternal(slidesClipboard(this._c.editor.deck, ids), text);
      if (event?.clipboardData) {
        setClipboardData(event.clipboardData, SLIDE_CLIPBOARD, text, content);
        event.preventDefault();
        event.stopPropagation();
      } else this._writeCopiedText(content);
      this._slideClipboard = text;
      if (cut) {
        this._c.editStructure(() => ids.map((slideId) => ({ type: "deleteSlide", slideId })), "スライドの切り取り", ids);
        this._h.chrome().focusSlideList?.();
      } else this._c.setStatus("スライドをコピーしました");
    } catch (error) {
      this._c.setStatus(String(error), true);
    }
  }
  pasteSlides(text: string): void {
    if (this._h.options.designMode || this._c.previewId !== null || this._c.textEditing?.busy) return;
    const before = this._c.editor.deck;
    let copiedImages: Record<string, Uint8Array> = {};
    this._c.editStructure(
      () => {
        const last = before.slides.findLastIndex((s) => this._c.selectedSlides.has(s.id));
        const result = decodeSlides(
          before,
          this._c.images,
          text,
          Math.min((last >= 0 ? last : this._c.slideIndex) + 1, before.slides.length),
          this.documentCodec,
        );
        copiedImages = result.images;
        Object.assign(this._c.images, copiedImages);
        return result.operations;
      },
      "スライドの貼り付け",
      [],
    );
    if (this._c.editor.deck === before) {
      for (const id of Object.keys(copiedImages)) delete this._c.images[id];
      return;
    }
    this._slideClipboard = text;
    this._c.select([]);
    this._h.chrome().focusSlideList?.();
  }
  copySelection(cut = false): void {
    try {
      const text = this._copyElements(cut);
      this._elementClipboard = text;
      this._writeCopiedText(this._elementClipboardContent(text));
      if (cut) this._c.editStructure(() => this._c.selection.map((elementId) => ({ type: "deleteElement", elementId })), "要素の切り取り");
      else this._c.setStatus("要素をコピーしました");
    } catch (error) {
      this._c.setStatus(String(error), true);
    }
  }
  private _elementClipboardContent(internal: string) {
    const slide = this._c.editor.deck.slides[this._c.slideIndex]!;
    return clipboardWithInternal(
      elementsClipboard(
        slide.elements.filter((el) => this._c.selection.includes(el.id)),
        slideTheme(this._c.editor.deck, slide),
      ),
      internal,
    );
  }
  private _writeClipboard(content: ClipboardContent): Promise<void> {
    if (this._h.options.writeClipboard) return this._h.options.writeClipboard(content);
    const win = this._h.doc.defaultView;
    if (!win?.navigator.clipboard?.write || !win.ClipboardItem)
      return Promise.reject(new Error("この環境ではクリップボードへ書き込めません"));
    return win.navigator.clipboard.write([new win.ClipboardItem(content)]);
  }
  private _writeCopiedText(content: { text: string; html: string }): void {
    void this._writeClipboard(textClipboardContent(content)).catch((error) =>
      this._c.setStatus(`アプリ内にはコピーしました。外部へのコピーに失敗しました: ${String(error)}`, true),
    );
  }
  copyImage(target: "selection" | "slide"): void {
    void this.copyAsImage(target).then(
      () => this._c.setStatus("画像をコピーしました"),
      (error) => this._c.setStatus(String(error), true),
    );
  }
  /** 選択要素は透明背景で枠の範囲、スライドは背景を含めてPNGにする。ユーザー操作から呼ぶ。 */
  async copyAsImage(target: "selection" | "slide" = "selection"): Promise<void> {
    const deck = this._c.editor.drawingDeck();
    const slide = deck.slides[this._c.slideIndex];
    if (!slide) throw new Error("コピーするスライドがありません");
    const images = { ...this._c.images };
    const options = {
      ...this._c.renderOptions(),
      document: this._h.doc,
      width: 1280,
      resolveAssetUrl: (asset: ImageAsset) => {
        const bytes = images[asset.id];
        if (!bytes) throw new Error(`画像がありません: ${asset.id}`);
        let binary = "";
        for (let i = 0; i < bytes.length; i += 4096) binary += String.fromCharCode(...bytes.subarray(i, i + 4096));
        return `data:${asset.mimeType};base64,${btoa(binary)}`;
      },
    };
    const png = (
      target === "selection" ? renderElementsPng(deck, this._c.selection.slice(), options) : renderSlidePng(deck, slide.id, options)
    ).then((bytes) => new Blob([new Uint8Array(bytes)], { type: "image/png" }));
    // 描画完了を待つ前に書き込みを開始し、ユーザー操作の有効期間を保つ。
    void png.catch(() => {});
    await this._writeClipboard({ "image/png": png });
  }
  private _copyElements(cut: boolean): string {
    const text = encodeElements(this._c.editor.deck, [...this._c.selection], this._c.images, this.documentCodec);
    this._elementOrigins.set(this._c.editor, { text, slideId: this._c.currentSlideId(), cut });
    return text;
  }
  pasteElements(text: string): void {
    this._c.editStructure(() => {
      const origin = this._elementOrigins.get(this._c.editor);
      // 元の要素と重なる同一スライド内のコピーだけずらす。別文書・別スライド・切り取りは座標を保つ。
      const offset = origin?.text === text && origin.slideId === this._c.currentSlideId() && !origin.cut ? 180000 : 0;
      const pasted = decodeElements(this._c.editor.deck, this._c.currentSlideId(), text, offset, this.documentCodec);
      Object.assign(this._c.images, pasted.images);
      return pasted.operations;
    }, "要素の貼り付け");
  }
  private _clipboardTarget(event: ClipboardEvent, allowEditing = false): boolean {
    // 起動直後のexecCommandはDOM選択がなくbodyへ届くため、キャンバス自身のフォーカスで所有者を補う。
    const canvasFocused = event.target === this._h.doc.body && this._h.doc.activeElement === this._h.element;
    if (!canvasFocused && (event.target as Element | null)?.closest?.("[data-slide-editor]") !== this._h.root) return false;
    return (
      !this._c.previewId &&
      (!this._c.textEditing || (allowEditing && !this._c.textEditing.busy)) &&
      !(event.target as Element | null)?.closest?.("input, textarea, select, .pg-presentation, .pg-thumb")
    );
  }

  onCopy = (event: ClipboardEvent): void => {
    const slideTarget = this._slideClipboardTarget(event);
    if (slideTarget) {
      if (slideTarget.closest("[data-slide-editor]") === this._h.root && event.clipboardData) this.copySlides(event.type === "cut", event);
      return;
    }
    if ((event.target as Element | null)?.closest?.('[data-custom-interactive="true"]')) return;
    if (!this._clipboardTarget(event) || !event.clipboardData) return;
    const selected = this._h.selectedTable();
    if (!selected) {
      if (!this._c.selection.length) return;
      try {
        const text = this._copyElements(event.type === "cut");
        setClipboardData(event.clipboardData, ELEMENT_CLIPBOARD, text, this._elementClipboardContent(text));
        event.preventDefault();
        this._elementClipboard = text;
        if (event.type === "cut") this._c.deleteSelection();
      } catch (error) {
        this._c.setStatus(String(error), true);
      }
      return;
    }
    const { table, range } = selected;
    event.preventDefault();
    const content = tableClipboard(table, slideTheme(this._c.editor.deck, this._c.editor.deck.slides[this._c.slideIndex]!), range);
    event.clipboardData.setData("text/plain", content.text);
    event.clipboardData.setData("text/html", content.html);
    if (event.type === "cut") this._h.commit(clearTableCells(this._c.editor.deck, table.id, range), "セルの切り取り");
  };

  onPaste = (event: ClipboardEvent): void => {
    const slideTarget = this._slideClipboardTarget(event);
    if (slideTarget) {
      if (
        slideTarget.closest("[data-slide-editor]") !== this._h.root ||
        this._h.options.designMode ||
        this._c.previewId !== null ||
        this._c.textEditing?.busy
      )
        return;
      const text = readInternalClipboard(event.clipboardData, SLIDE_CLIPBOARD, SLIDE_CLIPBOARD_PREFIX);
      if (text.startsWith(SLIDE_CLIPBOARD_PREFIX)) {
        event.preventDefault();
        event.stopPropagation();
        this.pasteSlides(text);
      }
      return;
    }
    if ((event.target as Element | null)?.closest?.('[data-custom-interactive="true"]')) return;
    if (!event.clipboardData || !this._clipboardTarget(event, true)) return;
    const elementText = readInternalClipboard(event.clipboardData, ELEMENT_CLIPBOARD, "cupptx-elements:");
    if (!this._c.textEditing && elementText.startsWith("cupptx-elements:")) {
      event.preventDefault();
      this.pasteElements(elementText);
      return;
    }
    if (!this._c.textEditing) {
      const selected = this._h.selectedTable();
      const imported = parseClipboardTable(
        this._h.doc,
        event.clipboardData.getData("text/html"),
        `table-${crypto.randomUUID()}`,
        selected?.table.frame ?? this._clipboardFrame(),
      );
      if (imported) {
        event.preventDefault();
        if (!selected) this._pasteExternalContent(event, imported);
        else {
          try {
            this._h.commit(
              pasteClipboardTable(this._c.editor.deck, selected.table.id, selected.range.row, selected.range.column, imported),
              "セルの貼り付け",
            );
          } catch (error) {
            this._c.setStatus(String(error), true);
          }
        }
        return;
      }
    }
    const images = [...event.clipboardData.files].filter((file) => file.type.startsWith("image/") || /\.(png|jpe?g|gif)$/i.test(file.name));
    if (images.length) {
      event.preventDefault();
      event.stopPropagation();
      void (async () => {
        for (const file of images) await this._c.insertImage(file);
      })().catch((error) => this._c.setStatus((error as Error).message, true));
      return;
    }
    if (this._c.textEditing) return;
    const selected = this._h.selectedTable();
    if (!selected) {
      this._pasteExternalContent(event);
      return;
    }
    const { table, range } = selected;
    event.preventDefault();
    try {
      if (!event.clipboardData.types.includes("text/plain")) return;
      this._h.commit(
        pasteTableTsv(this._c.editor.deck, table.id, range.row, range.column, event.clipboardData.getData("text/plain")),
        "セルの貼り付け",
      );
    } catch (error) {
      this._c.setStatus((error as Error).message, true);
    }
  };

  private _clipboardFrame() {
    const size = this._c.editor.deck.slideSize;
    return createFrame(Math.round(size.cx * 0.2), Math.round(size.cy * 0.2), Math.round(size.cx * 0.6), Math.round(size.cy * 0.3));
  }
  private _pasteExternalContent(event: ClipboardEvent, imported?: TableElement): void {
    const data = event.clipboardData!,
      html = data.getData("text/html"),
      text = data.getData("text/plain");
    const deck = this._c.editor.deck,
      slide = deck.slides[this._c.slideIndex];
    if (!slide) return;
    const frame = this._clipboardFrame();
    const id = `paste-${crypto.randomUUID()}`;
    let element: SlideElement | undefined = imported;
    if (!element) {
      let paragraphs = parseClipboardHtml(this._h.doc, html);
      if (!paragraphs.length && text)
        paragraphs = text
          .replace(/\r\n?/g, "\n")
          .split("\n")
          .map((line) => createParagraph(line ? [createTextRun(line)] : []));
      if (!paragraphs.length) return;
      element = createTextBox(id, frame, createTextBody(paragraphs, { autofit: { kind: "resizeShape" } }));
    }
    event.preventDefault();
    this._c.editStructure(
      () => [{ type: "insertElement", slideId: slide.id, parentId: null, index: slide.elements.length, element: element! }],
      "クリップボードから挿入",
    );
  }
}
