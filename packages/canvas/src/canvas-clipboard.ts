import { type Deck, OperationError } from "@ptica/core/app-api";
import {
  clearTableCells,
  createFrame,
  createParagraph,
  createTextBody,
  createTextBox,
  createTextRun,
  deleteElements,
  type Editor,
  type ImageAsset,
  pasteTableTsv,
  type SlideElement,
  slideSpace,
  slideTheme,
  type TableElement,
} from "@ptica/core/engine";
import { renderElementsPng, renderSlidePng } from "@ptica/renderer/adapter";
import { inInteractiveCustom } from "@ptica/renderer/engine";
import { parseClipboardHtml } from "@ptica/text-editor";
import type { CanvasHost } from "./canvas-host.ts";
import { selectedSlideIds } from "./canvas-state.ts";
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
import { editFailed, Refusal, requireFreeChildren } from "./failure.ts";
import { parseClipboardTable, pasteClipboardTable } from "./html-table-clipboard.ts";
import { decodeSlides, encodeSlides, SLIDE_CLIPBOARD, SLIDE_CLIPBOARD_PREFIX } from "./slide-clipboard.ts";

const PASTE_CELLS = "セルの貼り付け";

/** コピーと貼り付けの操作。 */
export type CanvasClipboardApi = Pick<
  CanvasClipboard,
  | "slideClipboard"
  | "elementClipboard"
  | "copySlides"
  | "pasteSlides"
  | "pasteSlidesFrom"
  | "copySelection"
  | "copyImage"
  | "copyAsImage"
  | "pasteElements"
>;

/** What copying and pasting use of the canvas. */
type ClipboardHost = Pick<
  CanvasHost,
  | "doc"
  | "root"
  | "slideElement"
  | "options"
  | "editor"
  | "model"
  | "editing"
  | "images"
  | "editable"
  | "renderOptions"
  | "selectedTable"
  | "commit"
  | "editStructure"
  | "select"
  | "showMessage"
  | "showFailure"
  | "deleteSelection"
  | "insertImages"
>;

/** 要素・スライド・画像のコピーと貼り付け。 */
export class CanvasClipboard {
  private readonly _h: ClipboardHost;

  constructor(host: ClipboardHost) {
    this._h = host;
  }

  private get documentCodec(): CanvasDocumentCodec {
    const codec = this._h.options.documentCodec;
    if (!codec) return basicDocumentCodec;
    const drawing = this._h.editor.drawing;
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
  copySlides(cut = false, event?: ClipboardEvent): void {
    if (this._h.options.designMode || !this._h.editable()) return;
    const ids = selectedSlideIds(this._h.model, this._h.editor.deck);
    if (!ids.length) return;
    try {
      const text = encodeSlides(this._h.editor.deck, ids, this._h.images, this.documentCodec);
      const content = clipboardWithInternal(slidesClipboard(this._h.editor.deck, ids), text);
      if (event?.clipboardData) {
        setClipboardData(event.clipboardData, SLIDE_CLIPBOARD, text, content);
        event.preventDefault();
        event.stopPropagation();
      } else this._writeCopiedText(content);
      this._slideClipboard = text;
      if (cut) {
        this._h.editStructure(() => ids.map((slideId) => ({ type: "deleteSlide", slideId })), {
          label: "スライドの切り取り",
          keepSlides: ids,
        });
      }
    } catch (error) {
      this._h.showFailure(editFailed(cut ? "スライドの切り取り" : "スライドのコピー"), error);
    }
  }
  pasteSlides(text: string): void {
    if (this._h.options.designMode || !this._h.editable()) return;
    const before = this._h.editor.deck;
    let copiedImages: Record<string, Uint8Array> = {};
    this._h.editStructure(
      () => {
        const last = before.slides.findLastIndex((s) => this._h.model.slides.selected.has(s.id));
        const result = decodeSlides(
          before,
          this._h.images,
          text,
          Math.min((last >= 0 ? last : this._h.model.slideIndex) + 1, before.slides.length),
          this.documentCodec,
        );
        copiedImages = result.images;
        Object.assign(this._h.images, copiedImages);
        return result.operations;
      },
      { label: "スライドの貼り付け", keepSlides: [] },
    );
    if (this._h.editor.deck === before) {
      for (const id of Object.keys(copiedImages)) delete this._h.images[id];
      return;
    }
    this._slideClipboard = text;
    this._h.select([]);
  }

  /**
   * Paste the slides that a paste event carries after the selected slides, for a host whose slide list received the
   * event. Returns false, and leaves the event alone, when it carries no slides or the document cannot change now.
   */
  pasteSlidesFrom(event: ClipboardEvent): boolean {
    if (this._h.options.designMode || !this._h.editable()) return false;
    const text = readInternalClipboard(event.clipboardData, SLIDE_CLIPBOARD, SLIDE_CLIPBOARD_PREFIX);
    if (!text.startsWith(SLIDE_CLIPBOARD_PREFIX)) return false;
    event.preventDefault();
    event.stopPropagation();
    this.pasteSlides(text);
    return true;
  }
  copySelection(cut = false): void {
    if (!this._h.editable()) return;
    try {
      const text = this._copyElements(cut);
      this._elementClipboard = text;
      this._writeCopiedText(this._elementClipboardContent(text));
      if (cut) this._h.editStructure(() => deleteElements(this._h.editor.deck, this._h.model.elements.ids), { label: "要素の切り取り" });
    } catch (error) {
      this._h.showFailure(editFailed(cut ? "要素の切り取り" : "要素のコピー"), error);
    }
  }
  private _elementClipboardContent(internal: string) {
    const ids = this._h.model.elements.ids,
      { deck } = slideSpace(this._h.editor.deck, ids),
      slide = deck.slides[this._h.model.slideIndex]!;
    return clipboardWithInternal(
      elementsClipboard(
        slide.elements.filter((el) => ids.includes(el.id)),
        slideTheme(deck, slide),
      ),
      internal,
    );
  }
  private _writeClipboard(content: ClipboardContent): Promise<void> {
    if (this._h.options.writeClipboard) return this._h.options.writeClipboard(content);
    const win = this._h.doc.defaultView;
    if (!win?.navigator.clipboard?.write || !win.ClipboardItem)
      return Promise.reject(
        new OperationError("unsupported-environment", "The clipboard cannot be written here. Give the canvas a writeClipboard option."),
      );
    return win.navigator.clipboard.write([new win.ClipboardItem(content)]);
  }
  private _writeCopiedText(content: { text: string; html: string }): void {
    void this._writeClipboard(textClipboardContent(content)).catch((error) =>
      this._h.showFailure("Ptica の中にはコピーしましたが、ほかのアプリへはコピーできませんでした", error),
    );
  }
  copyImage(target: "selection" | "slide"): void {
    void this.copyAsImage(target).then(
      () => this._h.showMessage("画像をコピーしました"),
      (error) => this._h.showFailure("画像としてコピーできませんでした", error, { label: "もう一度", run: () => this.copyImage(target) }),
    );
  }
  /** 選択要素は透明背景で枠の範囲、スライドは背景を含めてPNGにする。ユーザー操作から呼ぶ。 */
  async copyAsImage(target: "selection" | "slide" = "selection"): Promise<void> {
    const deck = this._h.editor.drawingDeck();
    const slide = deck.slides[this._h.model.slideIndex];
    if (!slide) throw new Refusal("no-slide-to-copy", "There is no shown slide to copy.");
    const images = { ...this._h.images };
    const options = {
      ...this._h.renderOptions(),
      document: this._h.doc,
      width: 1280,
      resolveAssetUrl: (asset: ImageAsset) => {
        const bytes = images[asset.id];
        if (!bytes) throw new OperationError("missing-media", `The image store has no bytes for the asset: ${asset.id}`);
        let binary = "";
        for (let i = 0; i < bytes.length; i += 4096) binary += String.fromCharCode(...bytes.subarray(i, i + 4096));
        return `data:${asset.mimeType};base64,${btoa(binary)}`;
      },
    };
    const png = (
      target === "selection"
        ? renderElementsPng(deck, this._h.model.elements.ids.slice(), options)
        : renderSlidePng(deck, slide.id, options)
    ).then((bytes) => new Blob([new Uint8Array(bytes)], { type: "image/png" }));
    // 描画完了を待つ前に書き込みを開始し、ユーザー操作の有効期間を保つ。
    void png.catch(() => {});
    await this._writeClipboard({ "image/png": png });
  }
  /** The shown slide, which copying and pasting elements need. */
  private _slideId(): string {
    const id = this._h.model.slideId;
    if (!id) throw new Refusal("needs-slide", "Copying and pasting elements need a shown slide.");
    return id;
  }
  private _copyElements(cut: boolean): string {
    if (cut) requireFreeChildren(this._h.editor.deck, this._h.model.elements.ids);
    const text = encodeElements(this._h.editor.deck, [...this._h.model.elements.ids], this._h.images, this.documentCodec);
    this._elementOrigins.set(this._h.editor, { text, slideId: this._slideId(), cut });
    return text;
  }
  pasteElements(text: string): void {
    // The images that the paste added, and the document that the paste started from.
    let copied: { deck: Deck; images: Record<string, Uint8Array> } | undefined;
    this._h.editStructure(
      () => {
        const origin = this._elementOrigins.get(this._h.editor);
        // Offset only a copy that would cover its original on the same slide. Another document, another slide or a cut
        // keeps the position.
        const offset = origin?.text === text && origin.slideId === this._slideId() && !origin.cut ? 180000 : 0;
        const pasted = decodeElements(this._h.editor.deck, this._slideId(), text, offset, this.documentCodec);
        copied = { deck: this._h.editor.deck, images: pasted.images };
        Object.assign(this._h.images, pasted.images);
        return pasted.operations;
      },
      { label: "要素の貼り付け" },
    );
    if (copied && this._h.editor.deck === copied.deck) for (const id of Object.keys(copied.images)) delete this._h.images[id];
  }
  private _clipboardTarget(event: ClipboardEvent, allowEditing = false): boolean {
    const active = this._h.doc.activeElement;
    // Another part of the page has the focus. VS Code sends execCommand events to the remaining DOM selection, which
    // may still be in the canvas.
    if (active && active !== this._h.doc.body && active.closest("[data-slide-editor]") !== this._h.root) return false;
    // execCommand right after startup has no DOM selection and reaches the body, so the canvas's own focus decides.
    const canvasFocused = event.target === this._h.doc.body && active === this._h.slideElement;
    if (!canvasFocused && (event.target as Element | null)?.closest?.("[data-slide-editor]") !== this._h.root) return false;
    return (
      this._h.editable() && (allowEditing || !this._h.editing) && !(event.target as Element | null)?.closest?.("input, textarea, select")
    );
  }

  onCopy = (event: ClipboardEvent): void => {
    if (inInteractiveCustom(event.target)) return;
    if (!this._clipboardTarget(event) || !event.clipboardData) return;
    const selected = this._h.selectedTable();
    if (!selected) {
      if (!this._h.model.elements.ids.length) return;
      try {
        const text = this._copyElements(event.type === "cut");
        setClipboardData(event.clipboardData, ELEMENT_CLIPBOARD, text, this._elementClipboardContent(text));
        event.preventDefault();
        this._elementClipboard = text;
        if (event.type === "cut") this._h.deleteSelection();
      } catch (error) {
        this._h.showFailure(editFailed(event.type === "cut" ? "要素の切り取り" : "要素のコピー"), error);
      }
      return;
    }
    const { table, range } = selected;
    event.preventDefault();
    const content = tableClipboard(table, slideTheme(this._h.editor.deck, this._h.editor.deck.slides[this._h.model.slideIndex]!), range);
    event.clipboardData.setData("text/plain", content.text);
    event.clipboardData.setData("text/html", content.html);
    if (event.type === "cut") this._h.commit(clearTableCells(this._h.editor.deck, table.id, range), "セルの切り取り");
  };

  onPaste = (event: ClipboardEvent): void => {
    if (inInteractiveCustom(event.target)) return;
    if (!event.clipboardData || !this._clipboardTarget(event, true)) return;
    const elementText = readInternalClipboard(event.clipboardData, ELEMENT_CLIPBOARD, "ptica-elements:");
    if (!this._h.editing && elementText.startsWith("ptica-elements:")) {
      event.preventDefault();
      this.pasteElements(elementText);
      return;
    }
    if (!this._h.editing) {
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
              pasteClipboardTable(this._h.editor.deck, selected.table.id, selected.range.row, selected.range.column, imported),
              PASTE_CELLS,
            );
          } catch (error) {
            this._h.showFailure(editFailed(PASTE_CELLS), error);
          }
        }
        return;
      }
    }
    const images = [...event.clipboardData.files].filter((file) => file.type.startsWith("image/") || /\.(png|jpe?g|gif)$/i.test(file.name));
    if (images.length) {
      event.preventDefault();
      event.stopPropagation();
      void this._h.insertImages(images).catch((error) => this._h.showFailure("画像を貼り付けられませんでした", error));
      return;
    }
    if (this._h.editing) return;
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
        pasteTableTsv(this._h.editor.deck, table.id, range.row, range.column, event.clipboardData.getData("text/plain")),
        PASTE_CELLS,
      );
    } catch (error) {
      this._h.showFailure(editFailed(PASTE_CELLS), error);
    }
  };

  private _clipboardFrame() {
    const size = this._h.editor.deck.slideSize;
    return createFrame(Math.round(size.cx * 0.2), Math.round(size.cy * 0.2), Math.round(size.cx * 0.6), Math.round(size.cy * 0.3));
  }
  private _pasteExternalContent(event: ClipboardEvent, imported?: TableElement): void {
    const data = event.clipboardData!,
      html = data.getData("text/html"),
      text = data.getData("text/plain");
    const deck = this._h.editor.deck,
      slide = deck.slides[this._h.model.slideIndex];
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
    this._h.editStructure(
      () => [{ type: "insertElement", slideId: slide.id, parentId: null, index: slide.elements.length, element: element! }],
      { label: "クリップボードから挿入" },
    );
  }
}
