// Putting new things on the slide: what each thing is made of, and where it goes. A person chooses the place with a press
// or a drag, or leaves it to the canvas, which looks for a free one.
import {
  createFrame,
  createShape,
  createTable,
  createTextBody,
  createTextBox,
  insertionFrame,
  locateElement,
  type Operation,
  points,
  type Rect,
  type SlideElement,
  type TextBody,
  textLength,
  themedDeck,
} from "@ptica/core/app-api";
import { isLineGeometry, shownElements, visualBounds } from "@ptica/core/engine";
import { measureTableCellHeights } from "@ptica/renderer/engine";
import type { CanvasHost } from "./canvas-host.ts";
import { shownSurface } from "./canvas-state.ts";
import { CONNECTOR_NAMES } from "./command-names.ts";
import { SHIFT } from "./element-clipboard.ts";
import { freePlace } from "./free-place.ts";
import type { Insertion } from "./insertion.ts";
import { buildLine, insertOperations, lineSize, type NewBox, type NewLine, type NewThing, PEN, type Point } from "./new-thing.ts";
import { type ConnectionSite, PlacingDrag, type PlacingKeys } from "./placing-drag.ts";

const EMPTY_TEXT = createTextBody([]);
/** The height of a box with one line of text. */
const lineHeight = ({ paragraphs, insets }: TextBody) => points((paragraphs[0]!.endStyle.size / 100) * 1.2) + insets.top + insets.bottom;
/** What a drag from the edge of a shape draws. */
const CONNECTOR: NewLine = { tool: "line", name: CONNECTOR_NAMES.elbow, connector: "elbow", arrow: true };

/** An empty placeholder shows only while the slide is edited, and what covers it is meant to. */
const isEmptyPlaceholder = (element: SlideElement) =>
  element.type === "shape" && element.placeholder !== undefined && (!element.text || !textLength(element.text));

/** What putting things on the slide uses of the canvas. */
type InsertionHost = Pick<
  CanvasHost,
  | "doc"
  | "slideElement"
  | "editor"
  | "model"
  | "images"
  | "zoom"
  | "guides"
  | "emuPerPx"
  | "editable"
  | "batch"
  | "enterMode"
  | "exitMode"
  | "select"
  | "selectCells"
  | "startEditing"
  | "editStructure"
  | "afterCommit"
>;

export class CanvasInsertion {
  readonly #h: InsertionHost;
  /** What the person puts on the slide, and the session of the mode that it belongs to. */
  #held: { readonly session: number; readonly thing: NewThing } | undefined;

  constructor(host: InsertionHost) {
    this.#h = host;
  }

  /** What the person puts on the slide, while they choose the place. */
  get #thing(): NewThing | undefined {
    const { mode } = this.#h.model;
    return mode.kind === "place" && mode.session === this.#held?.session ? this.#held.thing : undefined;
  }

  /** The person puts a line on the slide, which connects to what it starts or ends at. */
  get line(): boolean {
    return this.#thing !== undefined && "connector" in this.#thing;
  }

  /** What to do next, for the status line. */
  get guidance(): string {
    const thing = this.#thing;
    if (!thing) return "";
    const how = "connector" in thing ? "始まりから終わりへドラッグする" : "置く所を押すかドラッグする";
    return `${thing.name}：${how}　Enter で中央　Esc でやめる`;
  }

  /** Lets go of the thing once the mode ended. */
  release(): void {
    if (!this.#thing) this.#held = undefined;
  }

  /** Lets the person choose the place. Without a slide to choose it on, the thing goes on a new one at once. */
  place(insertion: Insertion, after?: (id: string) => void): void {
    const { editable, afterCommit } = this.#h;
    if (editable()) this.placeThing(this.#prepare(insertion, after && ((id) => afterCommit(() => after(id)))));
  }

  placeThing(thing: NewThing): void {
    this.#h.batch(() => {
      if (this.#h.model.slideId === null) {
        this.addThing(thing);
        return;
      }
      this.#h.enterMode({ kind: "place", tool: thing.tool });
      this.#held = { session: this.#h.model.sessions, thing };
      // Enter and Escape are for the slide, and not for the button or the menu that the tool was chosen with.
      this.#h.slideElement.focus({ preventScroll: true });
    });
  }

  /** Puts a thing on the shown slide at once: from a point on, in EMU on the slide, or in a free place near the middle. */
  insert(insertion: Insertion, at?: Point): void {
    if (this.#h.editable()) this.addThing(this.#prepare(insertion), at);
  }

  /** Puts the thing that the person has in the middle. Returns whether there was one. */
  finishInMiddle(): boolean {
    const thing = this.#thing;
    if (!thing) return false;
    if (this.#h.editable()) this.addThing(thing);
    return true;
  }

  /**
   * Starts a drag that puts the thing that the person has on the slide, from a point in EMU. From a connection site of an
   * element, it draws a connector instead.
   */
  begin(start: Point, from?: ConnectionSite): PlacingDrag | undefined {
    const thing = from ? CONNECTOR : this.#thing;
    return thing && this.#h.editable() ? new PlacingDrag(this.#h, thing, start, from) : undefined;
  }

  /** Puts the thing on the slide where the drag ends, or where it began when the pointer did not move. */
  finish(drag: PlacingDrag, end: Point, keys: PlacingKeys, moved: boolean): void {
    if (!this.#h.editable()) return;
    if (moved) this.#add(drag.thing, (id) => drag.build(id, end, keys));
    else this.addThing(drag.thing, end);
  }

  /**
   * Where a thing of its standard size goes on a slide: from a point on, moved back onto the slide when it does not fit
   * there and away from another that begins there, or else in a free place near the middle.
   */
  standardPlace(thing: NewThing, slideId: string | null, at?: Point): Rect {
    const { deck } = this.#h.editor;
    const { slideSize } = deck;
    const surface = shownSurface({ slideId }, deck);
    const line = "connector" in thing;
    if (at) {
      const { cx, cy } = line ? lineSize(thing, slideSize) : thing.size({ cx: slideSize.cx - at.x, cy: slideSize.cy - at.y });
      const inside = (from: number, size: number, slide: number) => Math.round(Math.max(0, Math.min(from, slide - size)));
      const x = inside(at.x, cx, slideSize.cx),
        y = inside(at.y, cy, slideSize.cy);
      const taken = new Set(surface?.elements.map(({ frame }) => `${frame.x} ${frame.y}`));
      let by = 0;
      while (taken.has(`${x + by} ${y + by}`)) by += SHIFT;
      return { x: x + by, y: y + by, cx, cy };
    }
    const others = (surface ? shownElements(deck, surface) : []).filter((element) => !isEmptyPlaceholder(element)).map(visualBounds);
    return freePlace(line ? lineSize(thing, slideSize) : thing.size(slideSize), others, slideSize, !line && thing.shrinks);
  }

  /** Puts a thing of its standard size on the shown slide: see standardPlace. */
  addThing(thing: NewThing, at?: Point): void {
    const { x, y, cx, cy } = this.standardPlace(thing, this.#h.model.slideId, at);
    this.#add(thing, (id) =>
      "connector" in thing ? buildLine(id, thing, { x, y }, { x: x + cx, y: y + cy }) : thing.build(id, createFrame(x, y, cx, cy), false),
    );
  }

  /** Puts a thing on the shown slide, or on the first slide of a document without one, and selects it. */
  #add(thing: NewThing, make: (id: string) => SlideElement): void {
    const h = this.#h;
    const id = `element-${crypto.randomUUID()}`;
    h.batch(() => {
      for (const { asset, bytes } of thing.images ?? []) h.images[asset.id] = bytes;
      h.editStructure(
        () => {
          const { deck } = h.editor;
          const assets = (thing.images ?? []).map(({ asset }, index): Operation => ({
            type: "insertAsset",
            index: deck.assets.length + index,
            asset,
          }));
          return h.editor.storeDrawingOperations([...assets, ...insertOperations(deck, h.model.slideId, make(id))]);
        },
        { label: `${thing.name}の挿入` },
      );
      if (locateElement(h.editor.deck, id)) {
        h.select([id]);
        thing.after?.(id);
        return;
      }
      // The document refused it, and the canvas said why. The same thing would be refused again.
      for (const { asset } of thing.images ?? []) delete h.images[asset.id];
      h.exitMode("place");
    });
  }

  #prepare(insertion: Insertion, after?: (id: string) => void): NewThing {
    const { deck } = this.#h.editor;
    const { cx, cy } = deck.slideSize;
    const box = (width: number, height: number) => () => ({ cx: Math.round(cx * width), cy: Math.round(cy * height) });
    switch (insertion.kind) {
      case "text":
        return {
          tool: "text",
          name: "テキスト",
          // The text begins where the person pressed, also near an edge of the slide. The box grows with it.
          size: (room) => ({ cx: Math.round(Math.max(cx * 0.1, Math.min(cx * 0.4, room.cx))), cy: lineHeight(EMPTY_TEXT) }),
          shrinks: false,
          build: (id, frame, drawn) => createTextBox(id, frame, createTextBody([], { autofit: { kind: "resizeShape" }, wrap: drawn })),
          after: (id) => {
            this.#h.startEditing(id);
            after?.(id);
          },
        };
      case "shape":
        return {
          tool: "shape",
          name: "図形",
          size: box(0.2, 0.2),
          shrinks: true,
          build: (id, frame) =>
            createShape(id, insertion.geometry, frame, {
              line: PEN,
              ...(isLineGeometry(insertion.geometry) ? { fill: { kind: "none" } } : { text: EMPTY_TEXT }),
            }),
          after,
        };
      case "line":
        return { tool: "line", name: CONNECTOR_NAMES[insertion.connector], connector: insertion.connector, arrow: false, after };
      case "table":
        return this.#table(insertion.rows, insertion.columns, after);
      case "custom": {
        const { extensions } = this.#h.editor;
        const { extension, input, name } = insertion;
        const { cx, cy } = insertionFrame(deck.slideSize, extensions.definition(extension)?.create);
        return {
          tool: extension,
          name,
          size: () => ({ cx, cy }),
          shrinks: true,
          build: (id, frame) => extensions.createElement(extension, id, input, frame),
          after,
        };
      }
      case "element": {
        const { create, size, keepsRatio, name } = insertion;
        const { cx, cy } = insertionFrame(deck.slideSize, size);
        return {
          tool: "element",
          name,
          size: () => ({ cx, cy }),
          ...(keepsRatio && { ratio: cx / cy }),
          shrinks: true,
          build: (id, frame) => create(id, frame),
          after,
        };
      }
    }
  }

  #table(rows: number, columns: number, after?: (id: string) => void): NewBox {
    const { deck } = this.#h.editor;
    const { paragraphs, insets } = EMPTY_TEXT;
    const columnWidth = points(paragraphs[0]!.endStyle.size / 100) * 8 + insets.left + insets.right;
    const width = Math.round(Math.min(columnWidth * columns, deck.slideSize.cx * 0.7));
    /** Even rows that hold a line of text, also of the bold header, in a table of a width. */
    const rowHeight = (cx: number) => {
      const table = createTable("table", createFrame(0, 0, cx, rows), rows, columns);
      return Math.max(...Object.values(measureTableCellHeights(themedDeck(deck, this.#h.model.slideId), table, { document: this.#h.doc })));
    };
    return {
      tool: "table",
      name: "表",
      size: () => ({ cx: width, cy: rowHeight(width) * rows }),
      shrinks: false,
      build: (id, { x, y, cx, cy }, drawn) => {
        const height = drawn ? Math.max(rowHeight(cx), Math.round(cy / rows)) : Math.round(cy / rows);
        return createTable(id, createFrame(x, y, cx, height * rows), rows, columns);
      },
      after: (id) => {
        const table = locateElement(this.#h.editor.deck, id)!.element;
        if (table.type === "table") this.#h.selectCells({ tableId: id, anchor: table.cells[0]!.id, focus: table.cells[0]!.id });
        after?.(id);
      },
    };
  }
}
