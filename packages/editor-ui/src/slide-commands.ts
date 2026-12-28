// What a person does to whole slides. The buttons, the keys and the menus of the slide list and of the canvas share it.
import type { SlideCanvas } from "@ptica/canvas";
import {
  addSlideAfter,
  allSlidesHidden,
  type Deck,
  duplicateSlides,
  moveSlides,
  type Operation,
  resetSlideLayouts,
  setSlideLayouts,
  slideMoveTargets,
  toggleSlidesHidden,
} from "@ptica/core/engine";

/** What the history calls these edits. */
export const HIDE_SLIDES = "スライドの非表示";
export const SHOW_SLIDES = "スライドの再表示";

/** Where the selected slides move to, as the position before which they go. */
const MOVES = {
  previous: (deck, ids) => slideMoveTargets(deck, ids).previous,
  next: (deck, ids) => slideMoveTargets(deck, ids).next,
  first: () => 0,
  last: (deck) => deck.slides.length,
} as const satisfies Record<string, (deck: Deck, ids: readonly string[]) => number>;
export type SlideMove = keyof typeof MOVES;

/**
 * The commands for slides, each one step of the history. They work on the slides that are selected in the list. A menu or
 * a popover passes those that it was opened for, since others can have changed the selection by the time of the choice.
 */
export class SlideCommands {
  readonly #canvas: SlideCanvas;
  readonly #takesEdits: (label: string) => boolean;

  /** takesEdits tells the person when the document cannot change now. */
  constructor(canvas: SlideCanvas, takesEdits: (label: string) => boolean) {
    this.#canvas = canvas;
    this.#takesEdits = takesEdits;
  }

  get selected(): string[] {
    return [...this.#canvas.state.slides.ids];
  }

  /** Adds a slide after the one that shows, and shows it. Without a layout it gets the one that follows there. */
  add(layoutId?: string): void {
    const id = `slide-${crypto.randomUUID()}`;
    this.#edit("スライドの追加", [], (deck) => addSlideAfter(deck, id, this.#canvas.state.slideId, layoutId));
  }

  duplicate(ids = this.selected): void {
    this.#edit("スライドの複製", ids, (deck) => duplicateSlides(deck, ids));
  }

  delete(ids = this.selected): void {
    this.#edit("スライドの削除", ids, () => ids.map((slideId) => ({ type: "deleteSlide", slideId })));
  }

  move(to: SlideMove, ids = this.selected): void {
    this.#edit("スライドの移動", ids, (deck) => moveSlides(deck, ids, MOVES[to](deck, ids)));
  }

  canMove(to: SlideMove, ids = this.selected): boolean {
    const { deck } = this.#canvas.editor;
    return moveSlides(deck, ids, MOVES[to](deck, ids)).length > 0;
  }

  /** Leaves the slides out of a presentation, or shows them there again. */
  setHidden(hidden: boolean, ids = this.selected): void {
    this.#edit(hidden ? HIDE_SLIDES : SHOW_SLIDES, ids, (deck) =>
      allSlidesHidden(deck, ids) === hidden ? [] : toggleSlidesHidden(deck, ids),
    );
  }

  /** The layout that all of the slides have, or undefined when they differ or have none. */
  layout(ids = this.selected): string | undefined {
    const slides = this.#canvas.editor.deck.slides.filter(({ id }) => ids.includes(id));
    const used = new Set(slides.map(({ masterLayoutId }) => masterLayoutId));
    return used.size === 1 ? [...used][0] : undefined;
  }

  setLayout(layoutId: string, ids = this.selected): void {
    this.#edit("レイアウトの変更", ids, (deck) => setSlideLayouts(deck, ids, layoutId));
  }

  resetLayouts(ids = this.selected): void {
    this.#edit("レイアウトの形に戻す", ids, (deck) => resetSlideLayouts(deck, ids));
  }

  #edit(label: string, keepSlides: string[], run: (deck: Deck) => Operation[]): void {
    if (this.#takesEdits(label)) this.#canvas.editStructure(() => run(this.#canvas.editor.deck), { label, keepSlides });
  }
}
