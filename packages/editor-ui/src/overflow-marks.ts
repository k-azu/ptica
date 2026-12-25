// The mark at the lower edge of each text that runs out of its frame, whether the shape is selected or not. It opens a menu
// with the ways to fit the text. It is a part of the canvas, so that no presentation or export has it.
import { type CanvasPlugin, ContextMenu, type MenuItem, type SlideCanvas } from "@ptica/canvas";
import {
  type Deck,
  type DescribedIssue,
  type Frame,
  framePointToParent,
  locateElement,
  type Operation,
  slideSpace,
  tableCellFrame,
} from "@ptica/core/engine";
import { icon } from "./editor-shell.ts";
import { elementEdit } from "./property-edit.ts";
import { FIX_NAMES, issueText, type SlideCheck, selectableId } from "./slide-check.ts";
import { AUTOFITS } from "./text-box-properties.ts";

const NAME = "文字を枠に合わせる方法";
const MENU_GAP = 12;
/** From the resize handle in the middle of the edge to the mark, both by their middle, so that both can be pressed. */
const BESIDE_HANDLE = 26;
/** The shortest edge that has room for the handles in its middle and at its end, and for the mark between them. */
const ROOM = 88;
/** From a shorter edge of a shape to the middle of the mark below it. On the edge it would hide most of a small shape. */
const BELOW = 20;

interface MarksHost {
  /** The root of the editor, which holds the menu. */
  readonly root: HTMLElement;
  /** Undefined until the editor made it, which is after the canvas. */
  readonly check: () => SlideCheck | undefined;
  readonly edit: (run: (deck: Deck) => Operation[], label: string) => void;
}

/** Where the mark of a text stands at the lower edge of its frame. Undefined once the text is gone. scale is CSS px per EMU. */
function markPlace(deck: Deck, { elementId, cellId }: DescribedIssue, scale: number): { x: number; y: number } | undefined {
  if (!locateElement(deck, elementId)) return undefined;
  const { element } = locateElement(slideSpace(deck, [elementId]).deck, elementId)!;
  // A flip turns the shape over, and the text keeps its lower edge.
  const frame: Frame = { ...element.frame, flipH: false, flipV: false };
  const cell = element.type === "table" ? element.cells.find(({ id }) => id === cellId) : undefined;
  const box = element.type === "table" && cell ? tableCellFrame(element, cell) : { x: 0, y: 0, cx: frame.cx, cy: frame.cy };
  const room = box.cx * scale >= ROOM;
  const aside = room ? BESIDE_HANDLE / scale : 0;
  // Below a cell is the next one.
  const below = room || cell ? 0 : BELOW / scale;
  return framePointToParent(frame, { x: box.x + box.cx / 2 + aside, y: box.y + box.cy + below });
}

export class OverflowMarks {
  readonly plugin: CanvasPlugin;
  readonly #h: MarksHost;
  readonly #menu: ContextMenu;
  readonly #marks = new Map<string, HTMLButtonElement>();
  #canvas!: SlideCanvas;
  #layer!: HTMLElement;

  constructor(host: MarksHost) {
    this.#h = host;
    this.#menu = new ContextMenu(host.root);
    this.plugin = {
      id: "ptica.overflow",
      create: ({ canvas, layer }) => {
        this.#canvas = canvas;
        this.#layer = layer;
        return { update: () => this.update(), dispose: () => this.#menu.dispose() };
      },
    };
  }

  /** Shows what the check found last, at the place where the texts are now. */
  update(): void {
    const { gesture, mode, view } = this.#canvas.state;
    // The frames move in a drag, and a tool takes each press on the slide.
    const free = gesture === null && (mode.kind === "select" || mode.kind === "text");
    const deck = this.#canvas.shownDeck();
    const { cx, cy } = deck.slideSize;
    const shown = new Set<string>();
    const marked = free ? (this.#h.check()?.marked ?? []) : [];
    const scale = marked.length && (this.#layer.offsetWidth * view.zoom) / cx;
    for (const issue of marked) {
      const place = markPlace(deck, issue, scale);
      if (!place) continue;
      const key = JSON.stringify([issue.elementId, issue.cellId]);
      shown.add(key);
      const mark = this.#marks.get(key) ?? this.#create(key);
      mark.title = issueText(issue);
      mark.setAttribute("aria-label", mark.title);
      mark.onclick = () => this.#open(mark, issue);
      Object.assign(mark.style, { left: `${(place.x / cx) * 100}%`, top: `${(place.y / cy) * 100}%` });
    }
    for (const [key, mark] of this.#marks)
      if (!shown.has(key)) {
        mark.remove();
        this.#marks.delete(key);
      }
    if (shown.size) this.#layer.style.setProperty("--pg-screen-px", `${1 / view.zoom}px`);
  }

  #create(key: string): HTMLButtonElement {
    const doc = this.#layer.ownerDocument;
    const mark = doc.createElement("button");
    mark.type = "button";
    mark.className = "pg-overflow-mark";
    // Tab goes through the elements of the slide. The keyboard has the same choices in the panel.
    mark.tabIndex = -1;
    mark.setAttribute("aria-haspopup", "menu");
    mark.append(icon(doc, "warning"));
    // The press is not one on the slide, which would end the editing of the text, and leaves the cursor there.
    mark.addEventListener("pointerdown", (event) => {
      if (event.button === 0) event.stopPropagation();
    });
    mark.addEventListener("mousedown", (event) => event.preventDefault());
    for (const type of ["click", "dblclick"]) mark.addEventListener(type, (event) => event.stopPropagation());
    this.#marks.set(key, mark);
    this.#layer.append(mark);
    return mark;
  }

  #open(mark: HTMLButtonElement, issue: DescribedIssue): void {
    const { mode, busy } = this.#canvas.state;
    if (busy) return;
    if (mode.kind !== "text" || mode.elementId !== issue.elementId) {
      const id = selectableId(this.#canvas, issue.elementId);
      if (id) this.#canvas.select([id]);
    }
    this.#canvas.focus();
    const box = mark.getBoundingClientRect();
    const { innerWidth } = mark.ownerDocument.defaultView!;
    this.#menu.open(
      this.#items(issue),
      // Beside the mark, or under it in a narrow window, so that the mark still shows.
      ({ width }) => {
        const right = box.right + MENU_GAP;
        const left = [right, box.left - MENU_GAP - width].find((left) => left >= 0 && left + width <= innerWidth);
        return left === undefined ? { left: box.left, top: box.bottom + MENU_GAP / 2 } : { left, top: box.top + MENU_GAP / 2 };
      },
      mark.ownerDocument.activeElement as HTMLElement,
      NAME,
      mark,
    );
  }

  #items(issue: DescribedIssue): MenuItem[] {
    const { elementId, fixes } = issue;
    const run = (label: string, operations: (deck: Deck) => Operation[]) => ({
      label,
      run: () => {
        this.#h.edit(operations, label);
        // What the person chose shows at once whether it helped.
        this.#h.check()?.update({ now: true });
      },
    });
    const element = locateElement(this.#canvas.shownDeck(), elementId)?.element;
    const choices: MenuItem[] =
      element?.type !== "shape"
        ? fixes.map((fix) => run(FIX_NAMES[fix.code], fix.operations))
        : AUTOFITS.filter(([kind]) => kind !== "none").map(([kind, label]) => {
            if (element.text?.autofit.kind !== kind)
              return run(
                label,
                elementEdit(elementId, "shape", () => [{ type: "setTextBodyProps", elementId, props: { autofit: { kind } } }]),
              );
            // The setting is on, and the text still does not fit: the layout of the slide holds the frame, or it cannot shrink more.
            const expand = fixes.find(({ code }) => code === "expand-frame");
            return kind === "resizeShape" && expand
              ? run(label, expand.operations)
              : { label, disabled: true, reason: "この設定でも、文字が入りきりません。" };
          });
    return [...choices, { label: "このままにする", run: () => this.#h.check()?.leave(issue) }];
  }
}
