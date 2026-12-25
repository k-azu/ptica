// Keys on the canvas, handled in one order: a pointer gesture, then the search box, then an adjustment handle that has the
// focus, then a mode or the format brush, then find and format copying, then Space to pan, then the editing shortcuts. One
// Escape ends only the innermost state, and stepOut holds the order of the states.
//
// handleStateKey runs the steps up to the shortcuts and handleShortcut the shortcuts; a host calls them for keys
// pressed in its own UI. The text being edited takes keys at its own element, before the document sees them, so three
// steps listen earlier, in the capture phase: plugin keys, Escape for the search box, and Tab between table cells. Text
// editing ends with Escape at its element, which is why the mode step here does not see a text mode.
import {
  changeTableAxis,
  connectorLocalPoints,
  insertConnectorSegmentDetour,
  isCurvedConnector,
  isRoutedConnector,
  locateElement,
  parentVectorToFrame,
} from "@ptica/core/engine";
import { formatHandle, type PointHandle, parseHandle } from "@ptica/interaction";
import { inInteractiveCustom } from "@ptica/renderer/engine";
import type { CanvasGesture } from "./canvas-api.ts";
import type { CanvasHost } from "./canvas-host.ts";
import { handleCanvasShortcut, type ShortcutHost, typingPlace } from "./canvas-shortcuts.ts";
import { elementBeside, textSlotNames } from "./canvas-state.ts";
import { COMMAND_NAMES } from "./command-names.ts";
import { type CanvasKeyName, canvasKeys, placingKeys, shapingKeys } from "./key-table.ts";
import { DRAG_LABELS } from "./labels.ts";

/** What the keys use of the canvas. */
type KeyHost = ShortcutHost &
  Pick<
    CanvasHost,
    | "root"
    | "surface"
    | "slideElement"
    | "options"
    | "editing"
    | "disposed"
    | "shownDeck"
    | "formatCopied"
    | "pointer"
    | "zoom"
    | "emuPerPx"
    | "editable"
    | "batch"
    | "afterCommit"
    | "exitMode"
    | "stepOut"
    | "reveal"
    | "copyFormat"
    | "pasteFormat"
    | "stepTextSize"
    | "openFind"
    | "dismissFind"
    | "openObjectMenu"
    | "keyDownPlugins"
    | "selectedTable"
    | "holdToPan"
    | "points"
    | "choosePoint"
    | "editStructure"
  >;

/** The result of a step: true when it took the key, undefined to pass it on. */
type Step = (e: KeyboardEvent) => true | undefined;

/** The handles that change the form of a shape or the way of a connector. */
const ADJUST_HANDLE = '.cx-handles [data-handle^="adjust:"]';
/** Those of a freeform whose points are edited. A line between two points also has the area around it, which takes no focus. */
const POINT_HANDLE = `${ADJUST_HANDLE}, .cx-handles button[data-handle^="segment:"]`;
/** How far from a side of a connector a key puts a detour, in CSS pixels. */
const DETOUR = 24;
/** The fields where a person sets a value and types no text. */
const WITHOUT_TEXT = 'select, input:is([type="checkbox"], [type="radio"], [type="range"], [type="color"])';
const ARROWS: Record<string, readonly [number, number]> = { ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] };
const target = (e: KeyboardEvent) => e.target as Element | null;
const isEscape = (e: KeyboardEvent) => canvasKeys.find(e) === "escape";
/** The shortcuts that edit the selection in place: during drawing they belong to the tool. */
const DRAWING_KEYS = new Set<CanvasKeyName | undefined>(["delete", "nudge"]);
/** A move, a resize or a marquee: Escape cancels it, and plugins get no keys while it lasts. A drag over table cells does neither. */
const takesKeys = (gesture: CanvasGesture | null) => gesture !== null && gesture !== "cells";
const taken = (e: KeyboardEvent): true => {
  e.preventDefault();
  e.stopPropagation();
  return true;
};

export class CanvasKeys {
  readonly #h: KeyHost;
  readonly #stateSteps: readonly Step[];

  constructor(host: KeyHost) {
    this.#h = host;
    this.#stateSteps = [
      (e) => this.#customElement(e),
      (e) => this.#handledInside(e),
      (e) => this.#alt(e),
      (e) => this.#gesture(e),
      (e) => this.#closeFind(e),
      (e) => this.#adjustHandle(e),
      (e) => this.#point(e),
      (e) => this.#mode(e),
      (e) => this.#cellTab(e),
      (e) => this.#elementTab(e),
      (e) => this.#findAndFormat(e),
      (e) => this.#objectMenu(e),
      (e) => this.#field(e),
      (e) => this.#pan(e),
    ];
  }

  /** Capture phase on the root: plugins take keys before the text being edited does. */
  readonly onPluginKeyDown = (event: KeyboardEvent): void => {
    const h = this.#h;
    const element = target(event);
    if (
      !h.surface.contains(element) ||
      element?.closest?.("[data-slide-editor]") !== h.root ||
      element?.closest?.("input, textarea, select, button") ||
      inInteractiveCustom(element) ||
      event.defaultPrevented ||
      event.isComposing ||
      event.keyCode === 229 ||
      !h.editable() ||
      takesKeys(h.pointer.gesture)
    )
      return;
    if (h.keyDownPlugins(event)) taken(event);
    else this.#closeFind(event);
  };

  /** Capture phase on the slide: Tab moves between table cells, also out of the text of a cell, and between the texts of an element. */
  readonly onCellKeyDown = (e: KeyboardEvent): void => {
    const h = this.#h;
    const shortcut = canvasKeys.find(e);
    if (e.isComposing || e.keyCode === 229 || !h.editable() || (shortcut !== "next" && shortcut !== "previous")) return;
    if (h.editing?.textSlot) {
      this.#slotTab(e, h.editing.elementId, h.editing.textSlot, shortcut === "next" ? 1 : -1);
      return;
    }
    const selected = h.selectedTable();
    if (!selected) return;
    taken(e);
    const cells = selected.table.cells.toSorted((a, b) => a.row - b.row || a.column - b.column);
    const index = cells.findIndex((c) => c.id === (h.editing?.cellId ?? h.model.cells!.focus));
    const next = cells[index + (shortcut === "previous" ? -1 : 1)];
    const { table } = selected;
    h.batch(() => {
      h.exitMode("text");
      if (next) h.startEditing(table.id, { cellId: next.id });
      else if (shortcut === "previous") h.select([table.id]);
      else {
        h.editStructure(() => changeTableAxis(h.editor.deck, table.id, "row", table.rows.length, "insert"), {
          label: COMMAND_NAMES["row-after"],
        });
        const added = h.selectedTable()?.table.cells.find((cell) => cell.row === table.rows.length && cell.column === 0);
        if (added) h.startEditing(table.id, { cellId: added.id });
      }
    });
  };

  /** Past the last text and before the first one, the element is selected. */
  #slotTab(e: KeyboardEvent, id: string, slot: string, step: 1 | -1): void {
    const h = this.#h;
    taken(e);
    const slots = textSlotNames(locateElement(h.editor.deck, id)?.element);
    const textSlot = slots[slots.indexOf(slot) + step];
    h.batch(() => {
      h.exitMode("text");
      if (textSlot) h.startEditing(id, { textSlot });
    });
  }

  /**
   * Bubble phase on the document: keys pressed in this canvas, after the text being edited had them. The search box has
   * keys of its own.
   */
  readonly onKeyDown = (e: KeyboardEvent): void => {
    if (target(e)?.closest?.("[data-slide-editor], .pg-find") !== this.#h.root) return;
    if (!this.handleStateKey(e)) this.handleShortcut(e);
  };

  /** The public handleStateKey of the canvas. */
  handleStateKey(e: KeyboardEvent): boolean {
    if (this.#h.disposed) return false;
    for (const step of this.#stateSteps) if (step(e)) return true;
    return false;
  }

  /** The public handleShortcut of the canvas. */
  handleShortcut(e: KeyboardEvent): boolean {
    const h = this.#h;
    if (h.disposed) return false;
    const shortcut = canvasKeys.find(e);
    // A drawing tool has these keys. The selection shows no handles then, so they would edit what the person cannot see.
    if (h.model.mode.kind === "draw" && DRAWING_KEYS.has(shortcut)) return false;
    const node = target(e)?.closest?.<HTMLElement>("[data-handle]");
    const handle = node ? parseHandle(node.dataset.handle!) : undefined;
    const { mode } = h.model;
    // The person can also press a point and go on with the keys, which leaves the focus on the slide.
    const point: PointHandle | null | undefined =
      mode.kind === "vertices" ? mode.point : handle?.kind === "adjust" ? { kind: "adjust", index: handle.index } : undefined;
    if (point && shortcut === "nudge") {
      taken(e);
      this.#adjustByKey(mode.kind === "vertices" ? mode.elementId : node!.dataset.elementId!, point, e.key, e.shiftKey ? 10 : 1, !!node);
      return true;
    }
    if (mode.kind === "vertices" && shortcut === "delete") {
      taken(e);
      h.points.delete();
      h.slideElement.focus({ preventScroll: true });
      return true;
    }
    if (shortcut === "adjustShape" && h.model.mode.kind !== "text") {
      const [first] = this.#formHandles();
      if (!first) return false;
      first.focus({ preventScroll: true });
      return taken(e);
    }
    if (!handleCanvasShortcut(h, e)) return false;
    taken(e);
    return true;
  }

  /** Moves an adjustment handle or a line of a shape by a key press, and focuses the handle drawn for the result. */
  #adjustByKey(id: string, handle: PointHandle, key: string, step: number, focus: boolean): void {
    const h = this.#h;
    h.batch(() => {
      h.editStructure(
        () => {
          const element = locateElement(h.editor.drawingDeck(), id)?.element;
          if (element?.type !== "shape") return [];
          const adjustments = h.options.adjustments;
          if (!adjustments) return [];
          const x = ((key === "ArrowLeft" ? -step : key === "ArrowRight" ? step : 0) * h.emuPerPx()) / h.zoom;
          const y = ((key === "ArrowUp" ? -step : key === "ArrowDown" ? step : 0) * h.emuPerPx()) / h.zoom;
          const moved = parentVectorToFrame(element.frame, { x, y });
          if (handle.kind === "segment")
            return h.editor.storeDrawingOperations(adjustments.points?.bend(element, handle.index, moved) ?? []);
          const point = adjustments.handles(element).find((point) => point.index === handle.index);
          if (!point) return [];
          return h.editor.storeDrawingOperations(adjustments.move(element, point.index, { x: point.x + moved.x, y: point.y + moved.y }));
        },
        { label: handle.kind === "segment" ? DRAG_LABELS.bend : DRAG_LABELS.adjust },
      );
      if (focus) this.#focusHandle(handle);
    });
  }

  /** Focuses the handle that is drawn for the state to come. */
  #focusHandle(handle: PointHandle): void {
    const h = this.#h;
    const name = formatHandle(handle);
    h.afterCommit(() => h.slideElement.querySelector<HTMLElement>(`button[data-handle="${name}"]`)?.focus({ preventScroll: true }));
  }

  /** While the points of a freeform are edited, Tab goes from one to the next, and Space puts one on a line. */
  #point(e: KeyboardEvent): true | undefined {
    const h = this.#h;
    if (h.model.mode.kind !== "vertices") return undefined;
    const node = target(e)?.closest?.<HTMLElement>(POINT_HANDLE);
    if (!node && target(e) !== h.slideElement) return undefined;
    const shortcut = canvasKeys.find(e);
    if (shortcut === "next" || shortcut === "previous") {
      const step = shortcut === "next" ? 1 : -1;
      const handles = [...h.slideElement.querySelectorAll<HTMLElement>(POINT_HANDLE)];
      const next = node ? handles[handles.indexOf(node) + step] : handles.at(step > 0 ? 0 : -1);
      const point = h.points.handle(next ? parseHandle(next.dataset.handle!) : undefined);
      h.batch(() => {
        h.choosePoint(point ?? null);
        if (point) this.#focusHandle(point);
        else h.slideElement.focus({ preventScroll: true });
      });
      return taken(e);
    }
    const { point } = h.model.mode;
    if (shapingKeys.find(e) !== "addPoint" || point?.kind !== "segment") return undefined;
    h.batch(() => {
      h.points.add(point.index);
      const { mode } = h.model;
      if (node && mode.kind === "vertices" && mode.point) this.#focusHandle(mode.point);
    });
    return taken(e);
  }

  /** Keys in a custom element that takes input belong to it. Escape gives the input back to the canvas. */
  #customElement(e: KeyboardEvent): true | undefined {
    const h = this.#h;
    if (h.model.mode.kind !== "custom" || !inInteractiveCustom(target(e))) return undefined;
    if (isEscape(e)) {
      h.exitMode("custom");
      e.preventDefault();
    }
    e.stopPropagation();
    return true;
  }

  /** A key that the text being edited or another child handled stays here: passed on, VS Code would run it a second time. */
  #handledInside(e: KeyboardEvent): true | undefined {
    if (!e.defaultPrevented) return undefined;
    e.stopPropagation();
    return true;
  }

  /**
   * Alt on the slide modifies a drag to turn snapping off, so the host does not get it: VS Code moves the focus to the
   * menu bar when Alt is pressed and released alone, and a mouse action in the webview cannot undo that. While text is
   * being edited, the host gets it.
   */
  #alt(e: KeyboardEvent): true | undefined {
    const h = this.#h;
    if (e.key !== "Alt" || !h.surface.contains(e.target as Node) || target(e)?.closest?.('[contenteditable="true"]')) return undefined;
    e.stopPropagation();
    return h.pointer.gesture === "move" || h.pointer.gesture === "resize" || h.pointer.gesture === "place" ? undefined : true;
  }

  /** During a drag, Escape cancels it and Shift and Alt change its preview. */
  #gesture(e: KeyboardEvent): true | undefined {
    const pointer = this.#h.pointer;
    if (!takesKeys(pointer.gesture)) return undefined;
    // Also with Ctrl or Alt, which the person can hold for the drag.
    if (e.key === "Escape") pointer.onPointerCancel();
    else pointer.onDragModifier(e);
    return taken(e);
  }

  /** Escape closes the search box before it ends anything on the canvas, wherever the person went on in the meantime. */
  #closeFind(e: KeyboardEvent): true | undefined {
    return isEscape(e) && !e.isComposing && this.#h.dismissFind() ? taken(e) : undefined;
  }

  /** The handles of the form in the order of Tab: those that move, and then the sides at the ends of a connector. */
  #formHandles(): HTMLElement[] {
    const handles = [...this.#h.slideElement.querySelectorAll<HTMLElement>(POINT_HANDLE)];
    return handles.toSorted((a, b) => Number(b.matches(ADJUST_HANDLE)) - Number(a.matches(ADJUST_HANDLE)));
  }

  /**
   * Space puts a detour on the side of a connector whose handle has the focus. So does an arrow on a side at an end, which
   * does not move. The focus goes to the detour, which the arrows move.
   */
  #detour(e: KeyboardEvent, handle: HTMLElement): true | undefined {
    const h = this.#h;
    const id = parseHandle(handle.dataset.handle!) as PointHandle;
    const arrow = canvasKeys.find(e) === "nudge" ? ARROWS[e.key] : undefined;
    if (shapingKeys.find(e) !== "addPoint" && !(arrow && id.kind === "segment")) return undefined;
    const shape = locateElement(h.editor.drawingDeck(), handle.dataset.elementId!)?.element;
    if (shape?.type !== "shape" || !isRoutedConnector(shape) || isCurvedConnector(shape)) return undefined;
    const side = id.kind === "segment" ? id.index : id.index + 1;
    const from = connectorLocalPoints(shape)[side]!;
    const far = (DETOUR * h.emuPerPx()) / h.zoom;
    const by = arrow ? parentVectorToFrame(shape.frame, { x: arrow[0] * far, y: arrow[1] * far }) : { x: far, y: far };
    const detour = insertConnectorSegmentDetour(shape, side, { x: from.x + by.x, y: from.y + by.y });
    if (detour.length)
      h.batch(() => {
        h.editStructure(() => h.editor.storeDrawingOperations(detour), { label: DRAG_LABELS.detour });
        this.#focusHandle({ kind: "adjust", index: side + 1 });
      });
    return taken(e);
  }

  /** The adjustment handles, which the arrow keys move: Tab goes to the next one, and Escape or Tab past the last back to the slide. */
  #adjustHandle(e: KeyboardEvent): true | undefined {
    const h = this.#h;
    const handle = target(e)?.closest?.<HTMLElement>(POINT_HANDLE);
    const shortcut = canvasKeys.find(e);
    if (h.model.mode.kind === "vertices" || !handle || !h.slideElement.contains(handle)) return undefined;
    if (shortcut !== "escape" && shortcut !== "next" && shortcut !== "previous") return this.#detour(e, handle);
    const handles = this.#formHandles();
    const next = shortcut === "escape" ? undefined : handles[handles.indexOf(handle) + (shortcut === "next" ? 1 : -1)];
    (next ?? h.slideElement).focus({ preventScroll: true });
    return taken(e);
  }

  /**
   * Escape ends cropping, vertex editing, drawing, placing a new thing or the format brush, and leaves the selection.
   * Enter puts the new thing in the middle, and ends the other two that keep what the person did.
   */
  #mode(e: KeyboardEvent): true | undefined {
    const h = this.#h;
    const { mode, brush } = h.model;
    const finishes =
      mode.kind === "place"
        ? placingKeys.find(e) === "middle"
        : (mode.kind === "crop" || mode.kind === "vertices") && shapingKeys.find(e) === "finish";
    if (finishes && !target(e)?.closest?.("button:not([data-handle]), input, textarea, select, summary, a")) {
      // A held Enter that chose the tool in a menu is not meant for the slide.
      if (e.repeat) return taken(e);
      if (mode.kind === "place") h.insertion.finishInMiddle();
      else {
        h.exitMode(mode.kind);
        // The handle that has the focus goes away.
        h.slideElement.focus({ preventScroll: true });
      }
      return taken(e);
    }
    if (!isEscape(e)) return undefined;
    if (!brush && mode.kind !== "crop" && mode.kind !== "vertices" && mode.kind !== "draw" && mode.kind !== "place") return undefined;
    h.stepOut();
    if (target(e)?.closest?.("[data-handle]")) h.slideElement.focus({ preventScroll: true });
    return taken(e);
  }

  /**
   * Tab on the slide selects the next element, in the order they are drawn, which PowerPoint reads them in. Past the last
   * one the browser moves the focus out of the canvas.
   */
  #elementTab(e: KeyboardEvent): true | undefined {
    const h = this.#h;
    const shortcut = canvasKeys.find(e);
    if ((shortcut !== "next" && shortcut !== "previous") || e.target !== h.slideElement || h.model.mode.kind !== "select") return undefined;
    const id = elementBeside(h.model, h.shownDeck(), shortcut === "next" ? 1 : -1);
    if (!id) return undefined;
    h.batch(() => {
      h.select([id]);
      h.reveal([id]);
    });
    return taken(e);
  }

  /** Tab moves between the selected cells when the key comes from outside the slide, as from a host panel. */
  #cellTab(e: KeyboardEvent): true | undefined {
    const shortcut = canvasKeys.find(e);
    if (shortcut !== "next" && shortcut !== "previous") return undefined;
    if (!this.#h.model.cells || target(e)?.closest?.("input, textarea, select, button, summary")) return undefined;
    this.onCellKeyDown(e);
    return true;
  }

  /**
   * Ctrl+F and Ctrl+H open find, also from a field; Ctrl+Shift+C and Ctrl+Shift+V copy and paste a format, also while
   * editing text, and so do the keys for the size of the text. With nothing to give the format to, Ctrl+Shift+V pastes the
   * clipboard as plain text.
   */
  #findAndFormat(e: KeyboardEvent): true | undefined {
    const h = this.#h;
    const shortcut = canvasKeys.find(e);
    if (h.options.findPanel !== false && (shortcut === "find" || shortcut === "replace") && !target(e)?.closest?.("dialog")) {
      h.openFind(shortcut === "replace");
      return taken(e);
    }
    if (target(e)?.closest?.("input, textarea, select")) return undefined;
    let handled = false;
    if (shortcut === "copyFormat") handled = h.copyFormat();
    else if (shortcut === "pasteFormat" && h.formatCopied && h.model.elements.ids.length) {
      h.pasteFormat();
      handled = true;
    } else if (shortcut === "largerText" || shortcut === "smallerText") handled = h.stepTextSize(shortcut === "largerText" ? 1 : -1);
    return handled ? taken(e) : undefined;
  }

  /**
   * Space held on the slide lets a drag move the view. A focused button takes Space as a press, and a selected thing with
   * text as a character, as any other key of one character.
   */
  #pan(e: KeyboardEvent): true | undefined {
    const h = this.#h;
    if (canvasKeys.find(e) !== "pan" || e.isComposing || e.keyCode === 229) return undefined;
    if (!h.surface.contains(e.target as Node) || target(e)?.closest?.("button, summary, a") || typingPlace(h, e)) return undefined;
    h.holdToPan();
    return taken(e);
  }

  /** The menu of the selection, also of the text that is edited. */
  #objectMenu(e: KeyboardEvent): true | undefined {
    const h = this.#h;
    if (canvasKeys.find(e) !== "objectMenu" || !h.surface.contains(e.target as Node)) return undefined;
    if (target(e)?.closest?.("input, textarea, select")) return undefined;
    if (h.editing?.busy || !h.editable()) return true;
    h.openObjectMenu();
    return taken(e);
  }

  /** Keys pressed in a field belong to it. Only text that is typed has an undo of its own. */
  #field(e: KeyboardEvent): true | undefined {
    const field = target(e)?.closest?.('input, textarea, select, [contenteditable="true"]');
    if (!field) return undefined;
    const shortcut = canvasKeys.find(e);
    return (shortcut === "undo" || shortcut === "redo") && field.matches(WITHOUT_TEXT) ? undefined : true;
  }
}
