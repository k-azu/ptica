// The one popover for the link of a text: a URL, or a slide of the document. Ctrl+K, the menu, the bubble and the panel open it.
import { COMMAND_NAMES, editFailed, isOpenableUrl, type SlideCanvas } from "@ptica/canvas";
import { createParagraph, createTextRun, type Deck, getTextBody, linkAt, mixedTextKeys, type TextLink } from "@ptica/core/engine";
import { slideTitle } from "./changes/compare-rows.ts";
import { showFieldProblem } from "./field-problem.ts";
import { type ListItem, listBox } from "./list.ts";
import { type PlacePopover, Popover, placeBeside } from "./popover.ts";
import { PropertyFields } from "./property-fields.ts";

/** The words that the popover is for, in the CSS of the editor. */
const HIGHLIGHT = "pg-link-words";
const DELETED = "削除されたスライド";

const slideItems = (deck: Deck): ListItem[] =>
  deck.slides.map((slide, i) => ({ value: slide.id, label: `${i + 1}　${slideTitle(slide) || "文字のないスライド"}` }));

/** What a person reads of a link: the URL, or the number and the title of the slide. */
export const linkName = (deck: Deck, link: TextLink): string =>
  "url" in link ? link.url : (slideItems(deck).find(({ value }) => value === link.slideId)?.label ?? DELETED);

/** The link for what the person typed, or why there is none. */
export function typedLink(text: string): { url: string } | { problem: string } {
  const typed = text.trim();
  if (!typed) return { problem: "行き先を入力してください" };
  // The digits of a port tell localhost:3000 from a scheme.
  const scheme = /^[a-z][a-z\d+.-]*:(?!\d)/i.test(typed);
  const url = scheme ? typed : `${/^[^\s/@]+@[^\s/@]+$/.test(typed) ? "mailto:" : "https://"}${typed}`;
  if (isOpenableUrl(url)) return { url };
  return {
    problem:
      scheme && URL.canParse(url) ? "付けられるのは、http、https、mailto のリンクだけです" : "URL として読めません。入力を確かめてください",
  };
}

/** The text that gets the link, as it was when the popover opened. */
interface LinkedText {
  /** The words that are edited, or undefined when the whole text of the selection gets the link. */
  readonly words?: { readonly from: number; readonly to: number };
  /** The cursor in a text that is edited without a selection. */
  readonly caret?: number;
  /** null when parts of the text have different links. */
  readonly link: TextLink | null | undefined;
}

export class LinkPopover {
  readonly #canvas: SlideCanvas;
  readonly #slides: boolean;
  #open: { readonly popover: Popover; readonly subject: string; readonly text: LinkedText } | undefined;

  /** slides: whether the text can lead to a slide, which a layout cannot. */
  constructor(canvas: SlideCanvas, { slides }: { slides: boolean }) {
    this.#canvas = canvas;
    this.#slides = slides;
  }

  /** Opens beside the control that asks for it, which closes it again, or below the words that are edited. */
  toggle(control?: HTMLElement, place?: PlacePopover): void {
    const before = this.#open?.popover;
    before?.close(true);
    if (before && before.opener === control) return;
    const { surface } = this.#canvas.view.layout;
    const text = this.#text();
    const popover = new Popover(control ?? surface, {
      label: COMMAND_NAMES.link,
      role: "dialog",
      className: "pg-link-popover",
      onClose: () => {
        this.#open = undefined;
        this.#highlight(undefined);
      },
      ...(control ? { place } : { loose: true, place: (size) => this.#belowWords(size), focusOpener: () => this.#canvas.focus() }),
    });
    this.#open = { popover, subject: this.#subject(), text };
    const field = this.#draw(popover.element, text);
    this.#highlight(this.#range());
    popover.position();
    field.focus({ preventScroll: true });
    field.select();
  }

  close(): void {
    this.#open?.popover.close();
  }

  /** The canvas shows something else now. */
  update(): void {
    if (!this.#open) return;
    if (this.#open.subject !== this.#subject()) {
      this.close();
      return;
    }
    // The slide can be drawn again.
    this.#highlight(this.#range());
    this.#open.popover.position();
  }

  #subject(): string {
    const { slideId, selection, cells, mode } = this.#canvas.state;
    return JSON.stringify([slideId, selection, cells, mode]);
  }

  #text(): LinkedText {
    const canvas = this.#canvas;
    const { mode } = canvas.state;
    const { deck } = canvas.editor;
    if (mode.kind === "text") {
      const { anchor, focus } = mode.selection;
      const body = getTextBody(deck, mode.elementId, mode.cellId, mode.textSlot);
      const around = anchor === focus ? linkAt(body, anchor) : undefined;
      if (around) return { words: around, caret: anchor, link: around.link };
      if (anchor === focus) return { words: { from: anchor, to: anchor }, caret: anchor, link: undefined };
    }
    const link = mixedTextKeys(deck, canvas.text.targets()).has("link") ? null : canvas.text.currentFormat()?.style.link;
    if (mode.kind !== "text") return { link };
    const { anchor, focus } = mode.selection;
    return { words: { from: Math.min(anchor, focus), to: Math.max(anchor, focus) }, link };
  }

  #range(): Range | undefined {
    const words = this.#open?.text.words;
    return words && this.#canvas.text.drawnRange(words.from, words.to);
  }

  #belowWords(size: { width: number; height: number }): { left: number; top: number } {
    const words = this.#range()?.getBoundingClientRect();
    // An empty line has no words to measure.
    const box = words?.height
      ? words
      : (this.#canvas.view.selectionRects()?.frame ?? this.#canvas.view.layout.surface.getBoundingClientRect());
    return placeBeside(size, box, this.#canvas.view.layout.surface.ownerDocument.defaultView!);
  }

  /** The browser shows a selection only where the focus is. */
  #highlight(range: Range | undefined): void {
    const view = this.#canvas.view.layout.surface.ownerDocument.defaultView!;
    if (range) view.CSS?.highlights?.set(HIGHLIGHT, new view.Highlight(range));
    else view.CSS?.highlights?.delete(HIGHLIGHT);
  }

  /** Returns the field of the URL. */
  #draw(host: HTMLElement, { link }: LinkedText): HTMLInputElement {
    const { deck } = this.#canvas.editor;
    const doc = host.ownerDocument;
    const fields = new PropertyFields(host);
    const field = fields.input("link", "行き先", link && "url" in link ? link.url : "");
    field.placeholder = link === null ? "混在" : "https://example.com/price";
    field.inputMode = "url";
    field.maxLength = 2048;
    field.addEventListener("input", () => showFieldProblem(field, undefined));
    const applyUrl = () => {
      // An empty field takes the link away.
      if (!field.value.trim() && link !== undefined) {
        this.#apply(null);
        return;
      }
      const typed = typedLink(field.value);
      if ("url" in typed) this.#apply(typed);
      else {
        showFieldProblem(field, typed.problem);
        this.#open?.popover.position();
        field.focus({ preventScroll: true });
      }
    };
    field.addEventListener("keydown", (event) => {
      if (event.key !== "Enter" || event.isComposing) return;
      event.preventDefault();
      applyUrl();
    });
    if (this.#slides && deck.slides.length) {
      const items = slideItems(deck);
      const slideId = link && "slideId" in link ? link.slideId : undefined;
      if (slideId !== undefined && !items.some(({ value }) => value === slideId)) fields.note(`今の行き先は、${DELETED}です。`);
      const label = "この文書のスライド";
      const heading = doc.createElement("div");
      heading.className = "pg-list-heading";
      heading.setAttribute("aria-hidden", "true");
      heading.textContent = label;
      host.append(heading);
      listBox(host, { label, items, value: slideId, choose: (slideId) => this.#apply({ slideId }) });
    }
    const actions = doc.createElement("div");
    actions.className = "pg-link-actions";
    const add = (label: string, className: string, run: () => void) => {
      const button = doc.createElement("button");
      button.type = "button";
      button.className = className;
      button.textContent = label;
      button.addEventListener("click", run);
      actions.append(button);
    };
    if (link !== undefined) add("リンクを外す", "", () => this.#apply(null));
    add("決定", "pg-button", applyUrl);
    host.append(actions);
    return field;
  }

  #apply(link: TextLink | null): void {
    const canvas = this.#canvas;
    const { popover, text } = this.#open!;
    // What it changes is not a change around it.
    this.#open = undefined;
    const { words, caret } = text;
    try {
      if (words && caret !== undefined && words.from === words.to) {
        if (link) this.#insert(link, caret);
      } else {
        if (words && caret !== undefined) canvas.text.setSelection(words.from, words.to);
        canvas.text.format({ link });
        if (caret !== undefined) canvas.text.setSelection(caret, caret);
      }
    } catch (error) {
      canvas.showFailure(editFailed("リンクの変更"), error);
    }
    popover.close(true);
  }

  /** Without words to link, the person gets words that name the place. */
  #insert(link: TextLink, at: number): void {
    const canvas = this.#canvas;
    const { mode } = canvas.state;
    const format = canvas.text.currentFormat();
    if (mode.kind !== "text" || !format) return;
    const { elementId, cellId, textSlot } = mode;
    const { deck } = canvas.editor;
    const words =
      "url" in link
        ? link.url.replace(/^mailto:/, "")
        : slideTitle(deck.slides.find(({ id }) => id === link.slideId)) || linkName(deck, link);
    const target = { elementId, ...(cellId && { cellId }), ...(textSlot && { textSlot }) };
    const paragraphs = [createParagraph([createTextRun(words, { ...format.style, link })])];
    canvas.execute([{ type: "replaceText", ...target, from: at, to: at, paragraphs }], "リンクの追加");
    canvas.text.setSelection(at + words.length, at + words.length);
    // What the person types next is not part of the link.
    canvas.text.format({ link: null });
  }
}
