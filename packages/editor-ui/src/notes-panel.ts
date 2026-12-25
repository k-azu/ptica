// The notes of the shown slide, in their tab.
import type { Slide } from "@ptica/core/app-api";

/** A place in the text of the notes. */
interface NotesRange {
  readonly from: number;
  readonly to: number;
}

export class NotesPanel {
  readonly #host: HTMLElement;
  /** Applies what the person typed to the notes of a slide. */
  readonly #write: (slideId: string, notes: string) => void;
  /** The parts for the notes of one slide. They stay while it does, so that a change of others leaves the caret in place. */
  #shown: { slideId: string; title: HTMLElement; found: HTMLElement; field: HTMLTextAreaElement } | undefined;
  #match: (NotesRange & { slideId: string }) | undefined;

  constructor(host: HTMLElement, write: (slideId: string, notes: string) => void) {
    this.#host = host;
    this.#write = write;
  }

  /** Shows the notes of a slide by its place in the document, or nothing without one. */
  update(slide: Slide | undefined, index: number): void {
    if (!slide) {
      this.reset();
      this.#host.replaceChildren();
      return;
    }
    if (this.#shown?.slideId !== slide.id) this.#shown = this.#draw(slide.id);
    const { title, field } = this.#shown;
    title.textContent = `スライド${index + 1} のノート`;
    if (field.value !== slide.notes) {
      const { selectionStart, selectionEnd } = field;
      field.value = slide.notes;
      field.setSelectionRange(selectionStart, selectionEnd);
    }
    this.#showFound();
  }

  /** Forgets the slide, whose id can be that of another one in the next document. */
  reset(): void {
    this.#shown = undefined;
    this.#match = undefined;
  }

  /** Selects the words that the search found in the notes of a slide, or none. */
  showMatch(slideId: string | null, range: NotesRange | null): void {
    this.#match = slideId !== null && range ? { slideId, ...range } : undefined;
    this.#showFound();
  }

  /** Gives the keyboard to the notes, with the words selected. */
  select({ from, to }: NotesRange): void {
    this.showMatch(null, null);
    this.#shown?.field.focus();
    this.#shown?.field.setSelectionRange(from, to);
  }

  #draw(slideId: string) {
    const doc = this.#host.ownerDocument;
    const title = doc.createElement("h2");
    title.className = "pg-notes-title";
    const field = doc.createElement("textarea");
    field.setAttribute("aria-label", "発表者ノート本文");
    field.placeholder = "発表者ノートを入力";
    // A browser shows the selection of a text field only while it has the focus, which stays in the search box.
    const found = doc.createElement("div");
    found.className = "pg-notes-found";
    found.setAttribute("aria-hidden", "true");
    const text = doc.createElement("div");
    text.className = "pg-notes-text";
    text.append(found, field);
    field.addEventListener("input", () => {
      this.showMatch(null, null);
      this.#write(slideId, field.value);
    });
    field.addEventListener("scroll", () => {
      found.scrollTop = field.scrollTop;
    });
    this.#host.replaceChildren(title, text);
    return { slideId, title, found, field };
  }

  #showFound(): void {
    if (!this.#shown) return;
    const { slideId, found, field } = this.#shown;
    const match = this.#match?.slideId === slideId ? this.#match : undefined;
    found.replaceChildren();
    if (!match) return;
    const mark = found.ownerDocument.createElement("mark");
    mark.textContent = field.value.slice(match.from, match.to);
    found.append(field.value.slice(0, match.from), mark, field.value.slice(match.to));
    field.setSelectionRange(match.from, match.to);
    const { offsetTop, offsetHeight } = mark;
    if (offsetTop < field.scrollTop || offsetTop + offsetHeight > field.scrollTop + field.clientHeight)
      field.scrollTop = offsetTop - field.clientHeight / 2;
    found.scrollTop = field.scrollTop;
  }
}
