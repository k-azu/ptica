// The check of the shown slide for texts that overflow and the like. The footer counts the texts, each of them has a mark
// on the slide, and the format panel lists everything.
import { COMMAND_NAMES, type SlideCanvas } from "@ptica/canvas";
import { type DescribedIssue, describeSlideIssues, type IssueFix, type SlideIssueOptions, scanSlideIssues } from "@ptica/core";
import { type Deck, fitTableRows, locateElement } from "@ptica/core/app-api";
import { sameJson, type TextBody, themedDeck } from "@ptica/core/engine";
import { measureTextBody } from "@ptica/renderer/adapter";
import { onFontsChange } from "@ptica/renderer/engine";

/** The number of elements up to which a slide is checked in one go, and that one step of a longer check looks at. */
const CHUNK = 32;
/** How long a part of a check may take, in ms, so that it does not hold up typing and drawing. */
const SLICE_MS = 8;
/** How long the document must stay the same before the check, in ms, since the check lays out each text of the slide. */
const PAUSE_MS = 300;

/** How the check measures the shown slide. Its texts take the fonts and colors of its theme. */
export function issueOptions(canvas: SlideCanvas): SlideIssueOptions {
  const document = canvas.view.layout.surface.ownerDocument;
  const themed = themedDeck(canvas.editor.drawingDeck(), canvas.state.slideId);
  return {
    measure: (body, width) => measureTextBody(themed, body, width, { document }),
    tableHeights: (table) => canvas.tables.measure(table),
    fitTableRows: (deck, table) => fitTableRows(deck, table.id, canvas.tables.measure(table), "fit"),
  };
}

/** The names of the edits that correct an issue. */
export const FIX_NAMES = {
  "move-inside": "スライドの中へ移動",
  "restore-ratio": "縦横比を戻す",
  "standard-line-spacing": "行間を標準に戻す",
  "fit-rows": COMMAND_NAMES["fit-rows"],
  "expand-frame": "枠を広げる",
  "shrink-text": "文字を縮める",
} as const satisfies Record<IssueFix["code"], string>;

/** What the person reads of an issue. */
export function issueText({ issue }: DescribedIssue): string {
  switch (issue.code) {
    case "outside-slide":
      return "スライドの外にはみ出しています";
    case "image-distorted":
      return "画像の縦横比が変わっています";
    case "text-line-overlap":
      return "文字の行が重なっています";
    case "text-overflow":
      if (issue.cellId) return "セルの文字が入りきりません";
      return issue.withinInsets ? "文字が内側の余白にかかっています" : "文字がはみ出しています";
  }
}

/** The element on the shown slide that can be selected and that is or holds the element, such as its group. */
export function selectableId(canvas: SlideCanvas, id: string): string | undefined {
  const deck = canvas.shownDeck();
  const location = locateElement(deck, id);
  if (location?.slideIndex !== canvas.state.slideIndex) return undefined;
  return deck.slides[location.slideIndex]!.elements[location.path[0]!]!.id;
}

interface Overflow {
  elementId: string;
  cellId: string | undefined;
}

/** The text that an issue is about, or undefined when it is gone. */
function issueTextBody(deck: Deck, { elementId, cellId }: DescribedIssue): TextBody | undefined {
  const element = locateElement(deck, elementId)?.element;
  if (element?.type === "table") return element.cells.find(({ id }) => id === cellId)?.text;
  return element?.type === "shape" ? (element.text ?? undefined) : undefined;
}

export class SlideCheck {
  readonly #canvas: SlideCanvas;
  readonly #changed: () => void;
  readonly #stopFontWatch: () => void;
  #issues: readonly DescribedIssue[] = [];
  /** The document and the slide that were checked, or that wait for it. */
  #deck: Deck | undefined;
  #slideId: string | null = null;
  #timer: ReturnType<typeof setTimeout> | undefined;
  #state: "waiting" | "checking" | "done" = "done";
  /** The texts that the person leaves as they are, by the element or the cell. */
  readonly #left = new Map<string, TextBody>();

  constructor(canvas: SlideCanvas, changed: () => void) {
    this.#canvas = canvas;
    this.#changed = changed;
    this.#stopFontWatch = onFontsChange(canvas.view.layout.surface.ownerDocument, () => {
      this.#deck = undefined;
      this.update();
    });
  }

  /** What is wrong on the slide as it is now, or undefined while that is not known yet. */
  get issues(): readonly DescribedIssue[] | undefined {
    return this.#state === "done" ? this.#issues : undefined;
  }

  /**
   * Checks the shown slide if it changed, once the person pauses. With `now` it does not wait, and a slide with few
   * elements is checked when this returns.
   */
  update({ now = false } = {}): void {
    const deck = this.#canvas.editor.drawingDeck();
    const { slideId } = this.#canvas.state;
    const same = deck === this.#deck && slideId === this.#slideId;
    if (same && !(now && this.#state === "waiting")) return;
    clearTimeout(this.#timer);
    // Until the check ends, what was found before stands for the same slide, so that the count does not flicker.
    if (slideId !== this.#slideId) this.#issues = [];
    this.#deck = deck;
    this.#slideId = slideId;
    const slide = deck.slides.find(({ id }) => id === slideId);
    if (!slide) this.#done([]);
    else if (!now) {
      this.#state = "waiting";
      this.#timer = setTimeout(() => this.#check(deck, slide.id, slide.elements.length), PAUSE_MS);
    } else this.#check(deck, slide.id, slide.elements.length);
  }

  #check(deck: Deck, slideId: string, elements: number): void {
    const options = issueOptions(this.#canvas);
    if (elements <= CHUNK) {
      this.#done(describeSlideIssues(deck, slideId, options));
      return;
    }
    this.#state = "checking";
    const scan = scanSlideIssues(deck, slideId, options, CHUNK);
    const step = () => {
      const limit = performance.now() + SLICE_MS;
      let result = scan.next();
      while (!result.done && performance.now() < limit) result = scan.next();
      if (result.done) this.#done(result.value);
      else this.#timer = setTimeout(step, 0);
    };
    this.#timer = setTimeout(step, 0);
  }

  #done(issues: readonly DescribedIssue[]): void {
    this.#state = "done";
    this.#issues = issues;
    this.#changed();
  }

  get #texts(): readonly DescribedIssue[] {
    return this.#issues.filter(({ issue }) => issue.code === "text-overflow");
  }

  /** What to select for each text that overflows. Texts in one group select that group. */
  #overflows(): Overflow[] {
    const found = new Map<string, Overflow>();
    for (const { elementId, cellId } of this.#texts) {
      const id = selectableId(this.#canvas, elementId);
      if (id) found.set(JSON.stringify([id, cellId]), { elementId: id, cellId: id === elementId ? cellId : undefined });
    }
    return [...found.values()];
  }

  /** How many texts of the shown slide overflow. */
  get overflowing(): number {
    return this.#texts.length;
  }

  /** The texts that overflow and that the person did not leave as they are. */
  get marked(): readonly DescribedIssue[] {
    if (!this.#left.size) return this.#texts;
    const deck = this.#canvas.editor.drawingDeck();
    return this.#texts.filter((issue) => {
      const left = this.#left.get(issue.cellId ?? issue.elementId);
      return !left || !sameJson(left, issueTextBody(deck, issue));
    });
  }

  /** Leaves an overflowing text as it is. It has no mark until it changes. */
  leave(issue: DescribedIssue): void {
    const text = issueTextBody(this.#canvas.editor.drawingDeck(), issue);
    if (text) this.#left.set(issue.cellId ?? issue.elementId, text);
    this.#changed();
  }

  /** Selects the overflowing text after the selected one, or the first. */
  selectOverflow(): void {
    const { busy, selection, cells } = this.#canvas.state;
    if (busy) return;
    const overflows = this.#overflows();
    const current = overflows.findIndex(
      ({ elementId, cellId }) => selection.length === 1 && selection[0] === elementId && (!cellId || cells?.anchor === cellId),
    );
    const next = overflows[(current + 1) % overflows.length];
    if (!next) return;
    if (next.cellId) this.#canvas.selectCells({ tableId: next.elementId, anchor: next.cellId, focus: next.cellId });
    else this.#canvas.select([next.elementId]);
    this.#canvas.view.reveal([next.elementId]);
  }

  dispose(): void {
    clearTimeout(this.#timer);
    this.#stopFontWatch();
  }
}
