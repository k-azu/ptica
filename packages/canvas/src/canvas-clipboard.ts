import { type Deck, type Editor, OperationError, type SlideFit, type SlideLook } from "@ptica/core/app-api";
import {
  clearTableCells,
  deleteElements,
  type ImageAsset,
  sameJson,
  slideSpace,
  slideTheme,
  type TableElement,
  type TableRange,
} from "@ptica/core/engine";
import { renderElementsPng, renderSlidePng } from "@ptica/renderer/adapter";
import { inInteractiveCustom } from "@ptica/renderer/engine";
import type { CanvasHost } from "./canvas-host.ts";
import { selectedSlideIds } from "./canvas-state.ts";
import {
  type ClipboardContent,
  type ClipboardRepresentation,
  clipboardWithInternal,
  elementsClipboard,
  readInternalClipboard,
  setClipboardData,
  slidesClipboard,
  tableClipboard,
  textClipboardContent,
} from "./clipboard.ts";
import { COMMAND_NAMES } from "./command-names.ts";
import { basicDocumentCodec, type CanvasDocumentCodec } from "./document-codec.ts";
import { decodeElements, ELEMENT_CLIPBOARD, encodeElements } from "./element-clipboard.ts";
import { editFailed, Refusal, requireFreeChildren } from "./failure.ts";
import { decodeSlides, encodeSlides, SLIDE_CLIPBOARD, SLIDE_CLIPBOARD_PREFIX } from "./slide-clipboard.ts";
import { planSlideImport, type SlideImportPlan } from "./slide-import-plan.ts";

const SLIDE_PASTE = "スライドの貼り付け";

/** Slides that were pasted. `look` and `fit` are there when another one would make a difference. */
export interface PastedSlides {
  readonly slideIds: readonly string[];
  readonly look?: SlideLook;
  readonly fit?: SlideFit;
}
interface Pasted {
  readonly plan: (look: SlideLook, fit: SlideFit) => SlideImportPlan;
  /** The start of the IDs of the slides, and the merge key of the edits. */
  readonly prefix: string;
  readonly slideIds: readonly string[];
  readonly choices: { readonly look: boolean; readonly fit: boolean };
  readonly look: SlideLook;
  readonly fit: SlideFit;
  /** The document with the slides and nothing after them. */
  readonly editor: Editor;
  readonly version: number;
}

/** Copying and pasting. */
export type CanvasClipboardApi = Pick<
  CanvasClipboard,
  | "slideClipboard"
  | "elementClipboard"
  | "copySlides"
  | "pasteSlides"
  | "pasteSlidesFrom"
  | "pasteCopiedSlides"
  | "pastedSlides"
  | "changePastedSlides"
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
  | "documentKey"
  | "model"
  | "editing"
  | "images"
  | "editable"
  | "renderOptions"
  | "selectedTable"
  | "commit"
  | "batch"
  | "editStructure"
  | "paste"
  | "select"
  | "selectSlide"
  | "selectSlides"
  | "showMessage"
  | "showFailure"
>;

/** Whether a clipboard event is for a canvas: its slide has the focus, and no field in it. */
export function ownsClipboardEvent(
  { doc, root, slideElement, editable }: Pick<CanvasHost, "doc" | "root" | "slideElement" | "editable">,
  event: ClipboardEvent,
): boolean {
  if (inInteractiveCustom(event.target)) return false;
  const active = doc.activeElement;
  // Another part of the page has the focus. VS Code sends execCommand events to the remaining DOM selection, which
  // may still be in the canvas.
  if (active && active !== doc.body && active.closest("[data-slide-editor]") !== root) return false;
  // execCommand right after startup has no DOM selection and reaches the body, so the canvas's own focus decides.
  const canvasFocused = event.target === doc.body && active === slideElement;
  const target = event.target as Element | null;
  if (!canvasFocused && target?.closest?.("[data-slide-editor]") !== root) return false;
  return editable() && !target?.closest?.("input, textarea, select");
}

/** 要素・スライド・画像のコピーと貼り付け。 */
export class CanvasClipboard {
  private readonly _h: ClipboardHost;

  constructor(host: ClipboardHost) {
    this._h = host;
  }

  private get documentCodec(): CanvasDocumentCodec {
    const { documentCodec: codec = basicDocumentCodec } = this._h.options;
    const { drawing, extensions } = this._h.editor;
    return {
      saveDocument: (deck, images, options) => codec.saveDocument(deck, images, options),
      loadDocument(bytes, maxBytes) {
        const { deck, images } = codec.loadDocument(bytes, maxBytes);
        return { deck: extensions.prepare(drawing?.store(deck) ?? deck), images };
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
  private _copied: { readonly content: ClipboardRepresentation; readonly written: boolean } | undefined;
  /** What was copied last from here. Without `written`, the system clipboard does not have it. */
  get copied(): { readonly content: ClipboardRepresentation; readonly written: boolean } | undefined {
    return this._copied;
  }
  private _slideClipboard: string | null = null;
  /** What was copied last from the document that is open. */
  private _own: { readonly text: string; readonly document: string } | undefined;
  /** Another document can use the same slide IDs, so that a link in what is from there would lead to the wrong slide. */
  private _foreign(text: string): boolean {
    return this._own?.text !== text || this._own.document !== this._h.documentKey;
  }
  copySlides(cut = false, event?: ClipboardEvent): void {
    if (this._h.options.designMode || !this._h.editable()) return;
    const ids = selectedSlideIds(this._h.model, this._h.editor.deck);
    if (!ids.length) return;
    try {
      const text = encodeSlides(this._h.editor.deck, ids, this._h.images, this.documentCodec);
      const content = clipboardWithInternal(slidesClipboard(this._h.editor.deck, ids), text);
      if (event?.clipboardData) {
        setClipboardData(event.clipboardData, SLIDE_CLIPBOARD, text, content);
        this._copied = { content, written: true };
        event.preventDefault();
        event.stopPropagation();
      } else this._writeCopiedText(content);
      this._slideClipboard = text;
      this._own = { text, document: this._h.documentKey };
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
    const { editor, model } = this._h;
    const { deck } = editor;
    const last = deck.slides.findLastIndex((s) => model.slides.selected.has(s.id));
    const prefix = `paste-${crypto.randomUUID()}-`;
    const sameDocument = !this._foreign(text);
    this._h.batch(() => {
      try {
        const source = decodeSlides(text, this.documentCodec);
        const ids = source.deck.slides.map(({ id }) => id);
        const index = Math.min((last >= 0 ? last : model.slideIndex) + 1, deck.slides.length);
        const plan = (look: SlideLook, fit: SlideFit) =>
          planSlideImport(deck, this._h.images, source, ids, { index, prefix, look, fit, sameDocument });
        const first = plan("source", "contain");
        if (!this._insertPasted(first, prefix)) return;
        this._slideClipboard = text;
        const choices = {
          look: !sameDocument && first.ownDesign,
          fit: !sameJson(source.deck.slideSize, deck.slideSize),
        };
        this._pasted = { plan, prefix, choices, slideIds: first.slideIds, look: "source", fit: "contain", editor, version: editor.version };
      } catch (error) {
        this._h.showFailure(editFailed(SLIDE_PASTE), error);
      }
    });
  }
  private _insertPasted({ operations, images }: SlideImportPlan, mergeKey: string): boolean {
    const before = this._h.editor.deck;
    const added = Object.keys(images).filter((id) => !this._h.images[id]);
    Object.assign(this._h.images, images);
    this._h.editStructure(() => operations, { label: SLIDE_PASTE, keepSlides: [], mergeKey });
    if (this._h.editor.deck === before) {
      for (const id of added) delete this._h.images[id];
      return false;
    }
    this._h.select([]);
    return true;
  }
  private _pasted: Pasted | undefined;
  /**
   * The slides that were pasted last, with what a person can choose about them, or null when there is nothing to choose
   * or something else changed the document since.
   */
  get pastedSlides(): PastedSlides | null {
    const pasted = this._pasted;
    if (!pasted || pasted.editor !== this._h.editor || pasted.version !== pasted.editor.version) {
      // The other document and its images can go.
      this._pasted = undefined;
      return null;
    }
    const { slideIds, look, fit, choices } = pasted;
    if (!choices.look && !choices.fit) return null;
    return { slideIds, ...(choices.look && { look }), ...(choices.fit && { fit }) };
  }
  /** Pastes the slides of pastedSlides again in another way, in place of what they are now. It stays one step of undo. */
  changePastedSlides(choice: { readonly look?: SlideLook; readonly fit?: SlideFit }): void {
    if (!this.pastedSlides || !this._h.editable()) return;
    const pasted = this._pasted!;
    const { look, fit } = { ...pasted, ...choice };
    if (look === pasted.look && fit === pasted.fit) return;
    const { slideId, slides } = this._h.model;
    this._h.batch(() => {
      try {
        const next = pasted.plan(look, fit);
        if (!pasted.editor.cancel(pasted.prefix)?.ok) return;
        const done = this._insertPasted(next, pasted.prefix);
        if (!done) this._insertPasted(pasted.plan(pasted.look, pasted.fit), pasted.prefix);
        this._pasted = { ...pasted, ...(done && { look, fit }), version: pasted.editor.version };
        this._h.selectSlide(this._h.editor.deck.slides.findIndex(({ id }) => id === slideId));
        this._h.selectSlides([...slides.selected], slides.anchor);
      } catch (error) {
        this._h.showFailure(editFailed(SLIDE_PASTE), error);
      }
    });
  }

  /**
   * Paste the slides that a paste event carries after the selected slides, for a host whose slide list received the
   * event. Tells the person when it carries something else. Returns false when the document cannot change now.
   */
  pasteSlidesFrom(event: ClipboardEvent): boolean {
    if (this._h.options.designMode || !this._h.editable()) return false;
    const text = readInternalClipboard(event.clipboardData, SLIDE_CLIPBOARD, SLIDE_CLIPBOARD_PREFIX);
    event.preventDefault();
    event.stopPropagation();
    if (text.startsWith(SLIDE_CLIPBOARD_PREFIX)) this.pasteSlides(text);
    else this._h.showFailure(editFailed(COMMAND_NAMES.paste), new Refusal("no-slides-to-paste", "The clipboard holds no slides."));
    return true;
  }
  /** Paste the slides on the clipboard after the selected slides, as a menu does, which has no event to read them from. */
  pasteCopiedSlides(): Promise<void> {
    return this._h.paste({ slides: true });
  }
  copySelection(cut = false): void {
    if (!this._h.editable()) return;
    this._copy(cut, (content) => this._writeCopiedText(content));
  }

  /** Copies the selected cells or elements with write, and takes them away for a cut. */
  private _copy(cut: boolean, write: (content: ClipboardRepresentation, internal: string) => void): void {
    const label = COMMAND_NAMES[cut ? "cut" : "copy"];
    const { deck } = this._h.editor;
    const selected = this._h.selectedTable();
    try {
      if (selected) {
        const { table, range } = selected;
        write(this._cells(table, range), "");
        if (cut) this._h.commit(clearTableCells(deck, table.id, range), label);
        return;
      }
      const { ids } = this._h.model.elements;
      if (cut) requireFreeChildren(deck, ids);
      const internal = encodeElements(deck, [...ids], this._h.images, this.documentCodec);
      write(this._elementClipboardContent(internal), internal);
      this._elementClipboard = internal;
      this._own = { text: internal, document: this._h.documentKey };
      if (cut) this._h.editStructure(() => deleteElements(this._h.editor.deck, ids), { label });
    } catch (error) {
      this._h.showFailure(editFailed(label), error);
    }
  }
  private _cells(table: TableElement, range: TableRange): ClipboardRepresentation {
    const { deck } = this._h.editor;
    return tableClipboard(table, slideTheme(deck, deck.slides[this._h.model.slideIndex]!), range, this._h.documentKey);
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
  private _writeCopiedText(content: ClipboardRepresentation): void {
    const copied = { content, written: true };
    this._copied = copied;
    void this._writeClipboard(textClipboardContent(content)).catch((error) => {
      copied.written = false;
      this._h.showFailure("Ptica の中にはコピーしましたが、ほかのアプリへはコピーできませんでした", error);
    });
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
  /** The shown slide, which takes elements. */
  private _slideId(): string {
    const id = this._h.model.slideId;
    if (!id) throw new Refusal("needs-slide", "Pasting elements needs a shown slide.");
    return id;
  }
  pasteElements(text: string): void {
    // The images that the paste added, and the document that the paste started from.
    let copied: { deck: Deck; images: Record<string, Uint8Array> } | undefined;
    this._h.editStructure(
      () => {
        const pasted = decodeElements(this._h.editor.deck, this._slideId(), text, this.documentCodec, this._foreign(text));
        copied = { deck: this._h.editor.deck, images: pasted.images };
        Object.assign(this._h.images, pasted.images);
        return pasted.operations;
      },
      { label: COMMAND_NAMES.paste },
    );
    if (copied && this._h.editor.deck === copied.deck) for (const id of Object.keys(copied.images)) delete this._h.images[id];
  }

  onCopy = (event: ClipboardEvent): void => {
    const data = event.clipboardData;
    if (!data || !ownsClipboardEvent(this._h, event) || this._h.editing || !this._h.model.elements.ids.length) return;
    this._copy(event.type === "cut", (content, internal) => {
      if (internal) setClipboardData(data, ELEMENT_CLIPBOARD, internal, content);
      else {
        data.setData("text/plain", content.text);
        data.setData("text/html", content.html);
      }
      event.preventDefault();
      this._copied = { content, written: true };
    });
  };
}
