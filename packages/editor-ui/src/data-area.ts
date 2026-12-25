// The area under the canvas in which the person edits the data of an element, such as the table of the values of a chart. It
// takes its room from the canvas, so that the slide above keeps showing the element. What is in it comes from a UI extension.
import { canvasKeys, type SlideCanvas } from "@ptica/canvas";
import { locateElement, type SlideElement } from "@ptica/core/app-api";
import { actionList } from "./bubble-popovers.ts";
import type { EditorUiContext, EditorUiDataMenuItem, EditorUiDataView, EditorUiExtension } from "./extensions.ts";
import { propertyIcon } from "./icon-controls.ts";
import { type PlacePopover, Popover } from "./popover.ts";

interface DataAreaHost {
  readonly canvas: SlideCanvas;
  /** The grid whose first row is the canvas. */
  readonly workspace: HTMLElement;
  readonly ui: EditorUiContext;
  /** The part of the UI that edits an element. */
  extension(element: SlideElement): EditorUiExtension | undefined;
  /** It opened. */
  opened(): void;
}

/** What stays usable beside the element while its data is open: its handles, and the points that connect it. */
const HANDLES = "[data-handle], [data-element-move], .pg-connection-start";

export class DataArea {
  readonly #h: DataAreaHost;
  readonly #doc: Document;
  readonly #listening = new AbortController();
  #open:
    | {
        readonly id: string;
        readonly element: HTMLElement;
        readonly view: EditorUiDataView;
        readonly buttons: HTMLElement;
        popover?: Popover | undefined;
      }
    | undefined;

  constructor(host: DataAreaHost) {
    this.#h = host;
    this.#doc = host.workspace.ownerDocument;
    host.canvas.view.layout.surface.addEventListener("pointerdown", this.#pressed, { capture: true, signal: this.#listening.signal });
  }
  dispose(): void {
    this.#listening.abort();
    this.close();
  }

  /** The element whose data is open. */
  get elementId(): string | undefined {
    return this.#open?.id;
  }
  contains(node: Node | null): boolean {
    return this.#open?.element.contains(node) === true;
  }

  #element(id: string): SlideElement | undefined {
    const { canvas } = this.#h;
    const found = locateElement(canvas.editor.drawingDeck(), id);
    return found?.slideIndex === canvas.state.slideIndex ? found.element : undefined;
  }

  /** Opens the data of a selected element, and gives it the focus. Returns whether the element has data. */
  open(id: string): boolean {
    const { canvas } = this.#h;
    if (this.#open?.id === id) {
      this.#open.view.focus();
      return true;
    }
    const element = this.#element(id);
    if (!element || !canvas.canExecute("edit")) return false;
    const extension = this.#h.extension(element);
    if (!extension?.data) return false;
    this.close();
    const node = <K extends keyof HTMLElementTagNameMap>(tag: K, className: string, text = "") => {
      const made = this.#doc.createElement(tag);
      made.className = className;
      made.textContent = text;
      return made;
    };
    const area = node("section", "pg-data-area");
    area.setAttribute("aria-label", `${extension.label}のデータ`);
    const head = node("div", "pg-data-head");
    const note = node("p", "pg-data-note");
    note.setAttribute("role", "status");
    const buttons = node("div", "pg-data-buttons");
    const body = node("div", "pg-data-body");
    head.append(node("h3", "pg-data-title", "データ"), note, buttons);
    area.append(head, body);
    this.#h.workspace.append(area);
    let view: EditorUiDataView;
    try {
      view = extension.data.open(body, element, {
        ...this.#h.ui,
        say: (text) => {
          if (note.textContent !== (text ?? "")) note.textContent = text ?? "";
        },
      });
    } catch (error) {
      area.remove();
      throw error;
    }
    this.#open = { id, element: area, view, buttons };
    this.#drawButtons();
    area.addEventListener("keydown", this.#key);
    if (view.menu) body.addEventListener("contextmenu", this.#contextMenu);
    this.#h.opened();
    view.focus();
    return true;
  }

  /** The element whose data is open changed, or the selection did. */
  update(): void {
    const open = this.#open;
    if (!open) return;
    const { selection, gesture } = this.#h.canvas.state;
    const element = selection.length === 1 && selection[0] === open.id ? this.#element(open.id) : undefined;
    if (element) {
      open.view.update(element);
      this.#drawButtons();
      // The slide must not move under a press on another element, which can become a drag.
    } else if (!gesture) this.close();
  }

  /** back gives the focus to the canvas, where the element stays selected. */
  close(back = false): void {
    const open = this.#open;
    if (!open) return;
    this.#open = undefined;
    const focused = open.element.contains(this.#doc.activeElement);
    open.popover?.close();
    open.view.dispose?.();
    open.element.remove();
    if (back || focused) this.#h.canvas.focus();
  }

  #drawButtons(): void {
    const { view, buttons } = this.#open!;
    const actions = view.buttons?.() ?? [];
    const drawn = JSON.stringify(actions.map(({ label, reason }) => [label, reason]));
    if (buttons.dataset.drawn === drawn) return;
    const focused = [...buttons.children].indexOf(this.#doc.activeElement as Element);
    buttons.dataset.drawn = drawn;
    buttons.replaceChildren();
    const button = (label: string, className: string, run: () => void) => {
      const made = this.#doc.createElement("button");
      made.type = "button";
      made.className = className;
      made.textContent = label;
      made.onclick = run;
      buttons.append(made);
      return made;
    };
    const { menu } = view;
    if (menu) {
      const opener = button(menu.label, "pg-data-menu", () => this.#openMenu(opener));
      opener.setAttribute("aria-haspopup", "menu");
      opener.setAttribute("aria-expanded", "false");
      opener.append(propertyIcon(this.#doc, "chevron"));
    }
    for (const [i, { label, reason }] of actions.entries()) {
      // The data can have changed since the button was drawn.
      const made = button(label, "", () => {
        const now = view.buttons?.()[i];
        if (now && !now.reason) now.run();
      });
      if (reason) {
        made.setAttribute("aria-disabled", "true");
        made.title = reason;
      }
    }
    button("完了", "pg-outline", () => this.close(true));
    (buttons.children[focused] as HTMLElement | undefined)?.focus();
  }

  #openMenu(opener: HTMLElement, place?: PlacePopover): void {
    const open = this.#open!;
    const { menu } = open.view;
    if (!menu) return;
    if (open.popover) {
      open.popover.close();
      if (!place) return;
    }
    const popover = new Popover(opener, {
      label: menu.label,
      role: "group",
      className: "pg-bubble-popover",
      ...(place && { place }),
      focusOpener: () => open.view.focus(),
      onClose: () => {
        open.popover = undefined;
      },
    });
    open.popover = popover;
    const item = (action: EditorUiDataMenuItem) => ({
      label: action.label,
      icon: action.icon,
      run: action.run,
      ...(action.reason !== undefined && { disabled: true, reason: action.reason }),
    });
    actionList(
      popover.element,
      menu.label,
      menu.items().map((action) => action && item(action)),
      () => popover.close(true),
    );
    popover.position();
    popover.element.querySelector<HTMLElement>("button:not([aria-disabled])")?.focus({ preventScroll: true });
  }

  readonly #contextMenu = (event: MouseEvent): void => {
    if (event.shiftKey) return;
    event.preventDefault();
    event.stopPropagation();
    const { innerWidth, innerHeight } = this.#doc.defaultView!;
    // A key opens it at the place of the focus.
    const box = (event.target as Element).getBoundingClientRect();
    const [x, y] = event.button === 2 ? [event.clientX, event.clientY] : [box.left, box.bottom];
    const opener = this.#open!.buttons.querySelector<HTMLElement>(".pg-data-menu")!;
    this.#openMenu(opener, ({ width, height }) => ({
      left: Math.max(0, Math.min(x, innerWidth - width)),
      top: Math.max(0, Math.min(y, innerHeight - height)),
    }));
  };

  readonly #key = (event: KeyboardEvent): void => {
    if (event.isComposing || event.defaultPrevented) return;
    const { canvas } = this.#h;
    const key = canvasKeys.find(event);
    if (key === "escape") this.close(true);
    else if (key === "undo") canvas.undo();
    else if (key === "redo") canvas.redo();
    else return;
    event.preventDefault();
    event.stopPropagation();
  };

  /** A press beside the element only ends the editing. One on another element goes on, which selects that one. */
  readonly #pressed = (event: PointerEvent): void => {
    const { canvas } = this.#h;
    if (!this.#open || event.button !== 0 || canvas.state.mode.kind !== "select" || canvas.state.brush) return;
    const target = event.target as Element;
    const { surface } = canvas.view.layout;
    const box = surface.getBoundingClientRect();
    const onScrollBar =
      target === surface && (event.clientX >= box.left + surface.clientWidth || event.clientY >= box.top + surface.clientHeight);
    if (onScrollBar || target.closest(`${HANDLES}, [data-element-id]`)) return;
    event.preventDefault();
    event.stopPropagation();
    this.close(true);
  };
}
