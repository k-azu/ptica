// Takes in what a person pastes or drops on the slide: something copied in Ptica, or text, a table or images of another
// program. An event of the browser and the menu, which reads the clipboard itself, bring the same.
import { OperationError } from "@ptica/core/app-api";
import {
  addSlide,
  applyOperation,
  createFrame,
  createParagraph,
  createTextBody,
  createTextBox,
  createTextRun,
  type Frame,
  locateElement,
  type Paragraph,
  pasteTableTsv,
  points,
  type SlideElement,
} from "@ptica/core/engine";
import { inInteractiveCustom } from "@ptica/renderer/engine";
import { clipboardText, hasWords, parseClipboardHtml } from "@ptica/text-editor";
import { ownsClipboardEvent } from "./canvas-clipboard.ts";
import type { CanvasHost } from "./canvas-host.ts";
import { type ClipboardRepresentation, readInternalClipboard } from "./clipboard.ts";
import { COMMAND_NAMES } from "./command-names.ts";
import { ELEMENT_CLIPBOARD } from "./element-clipboard.ts";
import { editFailed, Refusal } from "./failure.ts";
import { parseClipboardTable, pasteClipboardTable } from "./html-table-clipboard.ts";
import { SLIDE_CLIPBOARD, SLIDE_CLIPBOARD_PREFIX } from "./slide-clipboard.ts";

const IMAGES_FAILED = "画像を入れられませんでした";
const DROP = "ドロップ";
/** The width of a box for text, as a part of the slide, where the slide has the room. */
const TEXT_WIDTH = { most: 0.6, least: 0.3 };

/** A point on the screen, in client coordinates. */
interface ScreenPoint {
  readonly x: number;
  readonly y: number;
}

/** What arrives, in the forms that Ptica takes. */
interface Arrival {
  readonly html: string;
  readonly text: string;
  /** Elements and slides that were copied in Ptica, in its own format. */
  readonly elements: string;
  readonly slides: string;
  readonly files: readonly File[];
}

const arrival = (data: Pick<DataTransfer, "getData">, files: Iterable<File> = []): Arrival => ({
  html: data.getData("text/html"),
  text: data.getData("text/plain"),
  elements: readInternalClipboard(data, ELEMENT_CLIPBOARD, "ptica-elements:"),
  slides: readInternalClipboard(data, SLIDE_CLIPBOARD, SLIDE_CLIPBOARD_PREFIX),
  files: [...files],
});
const texts = (types: ReadonlyMap<string, string>) => ({ getData: (type: string) => types.get(type) ?? "" });
const ownCopy = ({ html, text }: ClipboardRepresentation): Arrival =>
  arrival(
    texts(
      new Map([
        ["text/html", html],
        ["text/plain", text],
      ]),
    ),
  );

/** Reads the clipboard without an event. A browser may refuse it, and it does not give copied files. */
async function readClipboard(clipboard: Clipboard): Promise<Arrival> {
  const types = new Map<string, string>();
  const files: File[] = [];
  for (const item of await clipboard.read()) {
    for (const type of item.types) if (type.startsWith("text/")) types.set(type, await (await item.getType(type)).text());
    // An image in several formats is one image.
    const type = item.types.find((type) => type.startsWith("image/"));
    if (type) files.push(new File([await item.getType(type)], `image.${type.slice("image/".length).split("+")[0]}`, { type }));
  }
  return arrival(texts(types), files);
}

/** Where something that arrived goes. */
interface Landing {
  readonly at?: ScreenPoint | undefined;
  /** The picture placeholder that takes an image, or null for none. By default, it is the selected one. */
  readonly into?: string | null;
  /** Without the format of the text. */
  readonly plain?: boolean | undefined;
  /** It goes where the pointer is, and not into the selected cells. */
  readonly dropped?: boolean;
}

const isImage = ({ type, name }: File) => type.startsWith("image/") || /\.(png|jpe?g|gif|svg)$/i.test(name);
const plainParagraphs = (text: string) =>
  text
    .replace(/\r\n?/g, "\n")
    .split("\n")
    .map((line) => createParagraph(line ? [createTextRun(line)] : []));

/** What pasting and dropping use of the canvas. */
type PasteHost = Pick<
  CanvasHost,
  | "doc"
  | "root"
  | "slideElement"
  | "options"
  | "editor"
  | "model"
  | "editing"
  | "zoom"
  | "disposed"
  | "generation"
  | "pointer"
  | "clipboard"
  | "emuPerPx"
  | "editable"
  | "selectedTable"
  | "hit"
  | "outline"
  | "exitMode"
  | "commit"
  | "editStructure"
  | "insertImages"
  | "showFailure"
>;

export class CanvasPaste {
  readonly #h: PasteHost;
  /** What a person drags from the editor itself, such as a slide of the list or a part of the edited text. */
  #dragged: Node | undefined;

  constructor(host: PasteHost) {
    this.#h = host;
  }

  readonly onPaste = (event: ClipboardEvent): void => {
    if (!event.clipboardData || !ownsClipboardEvent(this.#h, event)) return;
    event.preventDefault();
    event.stopPropagation();
    this.#take(arrival(event.clipboardData, event.clipboardData.files), COMMAND_NAMES.paste, { at: this.#h.pointer.at });
  };

  /**
   * Pastes what is on the clipboard, as the menu does. `at` is where the person opened the menu, and `plain` leaves the
   * format of the text behind.
   */
  async paste({ at, plain }: Pick<Landing, "at" | "plain"> = {}): Promise<void> {
    const h = this.#h;
    if (!h.editable()) return;
    const place = () => `${h.generation} ${h.model.mode.kind === "text" && h.model.mode.session}`;
    const before = place();
    const failed = (error: unknown) => h.showFailure(editFailed(COMMAND_NAMES.paste), error);
    const clipboard: Partial<Clipboard> | undefined = h.doc.defaultView!.navigator.clipboard;
    const { copied } = h.clipboard;
    let content = copied && !copied.written ? ownCopy(copied.content) : undefined;
    if (!content && clipboard?.read) content = await readClipboard(clipboard as Clipboard).catch(() => undefined);
    // Without the clipboard of the system, what was copied here is all there is to paste.
    if (!content && copied) content = ownCopy(copied.content);
    if (h.disposed) return;
    if (!h.editable()) failed(new Refusal("not-editable", "The canvas cannot edit now: the host locked it or text is being composed."));
    else if (place() !== before)
      failed(new Refusal("document-changed", "The document or the edited text changed while the clipboard was read."));
    // An event of the browser can still have what the page may not read, such as a file.
    else if (!content || !(content.html || content.text || content.files.length))
      failed(new Refusal("clipboard-blocked", "The page cannot read the clipboard, or it holds nothing that the page can read."));
    else this.#take(content, COMMAND_NAMES.paste, { at, plain });
  }

  readonly onDragStart = (event: DragEvent): void => {
    this.#dragged = event.target as Node;
  };

  readonly onDragEnd = (): void => {
    this.#dragged = undefined;
  };

  /** Whether a drag comes from outside with something that can go on a slide. Its types tell it before the drop. */
  #takes({ dataTransfer }: DragEvent): boolean {
    if (!dataTransfer || this.#dragged?.isConnected) return false;
    return ["Files", "text/html", "text/plain"].some((type) => dataTransfer.types.includes(type));
  }

  readonly onDragOver = (event: DragEvent): void => {
    if (inInteractiveCustom(event.target)) return;
    const takes = this.#takes(event);
    if (!takes && !this.#dragged) return;
    // The browser would take the edited text out where it was, and not put it in where a person drops it.
    event.preventDefault();
    event.dataTransfer!.dropEffect = takes ? "copy" : "none";
    if (!takes) return;
    this.#h.outline(event.dataTransfer!.types.includes("Files") ? this.#placeholderAt(event) : undefined);
  };

  readonly onDragLeave = (): void => this.#h.outline(undefined);

  readonly onDrop = (event: DragEvent): void => {
    const h = this.#h;
    if (!this.#takes(event) || inInteractiveCustom(event.target)) return;
    event.preventDefault();
    h.outline(undefined);
    const content = arrival(event.dataTransfer!, event.dataTransfer!.files);
    if (!h.editable()) {
      const error = new Refusal("not-editable", "The canvas cannot edit now: the host locked it or text is being composed.");
      h.showFailure(content.files.length ? IMAGES_FAILED : editFailed(DROP), error);
      return;
    }
    const at = { x: event.clientX, y: event.clientY };
    const into = this.#placeholderAt(event) ?? null;
    const edited = h.editing && (event.target as Element | null)?.closest?.('[contenteditable="true"]');
    if (edited && !content.files.length) h.editing!.placeCaretAt(at.x, at.y);
    else h.exitMode("text");
    this.#take(content, DROP, { at, into, dropped: true });
  };

  /** The empty picture placeholder under the pointer, which takes an image. */
  #placeholderAt(event: DragEvent): string | undefined {
    const h = this.#h;
    const id = h.options.designMode ? undefined : h.hit(event.target);
    const element = id === undefined ? undefined : locateElement(h.editor.deck, id)?.element;
    return element?.type === "shape" && element.placeholder?.kind === "picture" ? id : undefined;
  }

  #take(content: Arrival, label: string, { at, into, plain = false, dropped = false }: Landing): void {
    const h = this.#h;
    const paragraphs = parseClipboardHtml(h.doc, content.html);
    const words = hasWords(paragraphs);
    // A spreadsheet and a text program add a picture of the same.
    const files = words || /<table[\s>]/i.test(content.html) ? [] : content.files;
    if (h.editing && !files.length && (words || content.text)) {
      const text = content.text || clipboardText(paragraphs);
      h.editing.paste(plain ? { text } : { html: content.html, text });
      return;
    }
    if (content.elements) {
      h.clipboard.pasteElements(content.elements);
      return;
    }
    if (content.slides && !h.options.designMode) {
      h.clipboard.pasteSlides(content.slides);
      return;
    }
    try {
      const cells = dropped ? undefined : h.selectedTable();
      const { cx, cy } = h.editor.deck.slideSize;
      const size = { cx: Math.round(cx * 0.6), cy: Math.round(cy * 0.3) };
      const table = parseClipboardTable(h.doc, content.html, `table-${crypto.randomUUID()}`, createFrame(0, 0, size.cx, size.cy));
      if (table) {
        if (cells) h.commit(pasteClipboardTable(h.editor.deck, cells.table.id, cells.range.row, cells.range.column, table), label);
        else this.#add({ ...table, frame: this.#frame(size, at) }, label);
      } else if (files.length) this.#insertImages(files, at, into);
      else if (cells && content.text)
        h.commit(pasteTableTsv(h.editor.deck, cells.table.id, cells.range.row, cells.range.column, content.text), label);
      else if (words || content.text) this.#add(this.#textBox(words ? paragraphs : plainParagraphs(content.text), at), label);
      else throw new Refusal("nothing-to-paste", "The clipboard holds no text, table or image.");
    } catch (error) {
      h.showFailure(editFailed(label), error);
    }
  }

  /** Where a point on the screen is on the slide, in EMU. */
  #onSlide({ x, y }: ScreenPoint): ScreenPoint {
    const { left, top } = this.#h.slideElement.getBoundingClientRect();
    const scale = this.#h.emuPerPx() / this.#h.zoom;
    return { x: (x - left) * scale, y: (y - top) * scale };
  }

  /** The frame of a new thing that begins at a point, moved back onto the slide when it does not fit there. */
  #frame({ cx, cy }: { cx: number; cy: number }, at: ScreenPoint | undefined): Frame {
    const { slideSize } = this.#h.editor.deck;
    const point = at && this.#onSlide(at);
    const inside = (from: number, size: number, slide: number) => Math.round(Math.max(0, Math.min(from, slide - size)));
    return createFrame(
      inside(point?.x ?? (slideSize.cx - cx) / 2, cx, slideSize.cx),
      inside(point?.y ?? (slideSize.cy - cy) / 2, cy, slideSize.cy),
      cx,
      cy,
    );
  }

  /** A box of the height of its lines, which grows with those that wrap. */
  #textBox(paragraphs: Paragraph[], at: ScreenPoint | undefined): SlideElement {
    const text = createTextBody(paragraphs, { autofit: { kind: "resizeShape" } });
    const { cx } = this.#h.editor.deck.slideSize;
    const room = at ? cx - this.#onSlide(at).x : cx;
    const height = text.paragraphs.reduce((sum, { endStyle }) => sum + points((endStyle.size / 100) * 1.2), 0);
    const size = {
      cx: Math.round(Math.max(cx * TEXT_WIDTH.least, Math.min(cx * TEXT_WIDTH.most, room))),
      cy: Math.round(height + text.insets.top + text.insets.bottom),
    };
    return createTextBox(`paste-${crypto.randomUUID()}`, this.#frame(size, at), text);
  }

  /** Puts an element on the shown slide, or on the first one of a document without slides, and selects it. */
  #add(element: SlideElement, label: string): void {
    const { deck } = this.#h.editor;
    const added = deck.slides.length ? [] : addSlide(deck, `slide-${crypto.randomUUID()}`);
    const { slides } = added.reduce((next, operation) => applyOperation(next, operation).deck, deck);
    const slide = slides[this.#h.model.slideIndex] ?? slides[0]!;
    this.#h.editStructure(
      () => [...added, { type: "insertElement", slideId: slide.id, parentId: null, index: slide.elements.length, element }],
      { label },
    );
  }

  /** Puts images on the slide, the first one at the point or into the placeholder. A file of another kind stays outside. */
  #insertImages(files: readonly File[], at: ScreenPoint | undefined, into: string | null | undefined): void {
    const failed = (error: unknown) => {
      if (!this.#h.disposed) this.#h.showFailure(IMAGES_FAILED, error);
    };
    const images = files.filter(isImage);
    void this.#h.insertImages(images, { at: at && this.#onSlide(at), into }).then(() => {
      if (images.length < files.length)
        failed(new OperationError("unsupported-media", "Only PNG, JPEG, GIF and SVG images go on a slide."));
    }, failed);
  }
}
