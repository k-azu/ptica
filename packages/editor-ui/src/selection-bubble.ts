// The bubble: a bar at the selection with the controls that are used most for it, as bubble-controls.ts lists them.
import type { MenuItem, SlideCanvas } from "@ptica/canvas";
import type { BubbleColor, BubbleContents, BubbleControl, BubbleFace } from "./bubble-controls.ts";
import {
  type Box,
  type BubblePlace,
  type BubbleSurroundings,
  EDGE_GAP,
  placeBubble,
  placePopover,
  type Size,
  shownControls,
  staysPlaced,
} from "./bubble-place.ts";
import { type ColorPicker, colorEdit, enableColorAlpha, markColorMixed } from "./color-picker.ts";
import { controlPlaces, placeOf } from "./control-places.ts";
import { icon } from "./editor-shell.ts";
import { glyph, isPropertyIcon, propertyIcon, tooltip } from "./icon-controls.ts";
import { fieldProblem, showFieldProblem } from "./property-fields.ts";

interface BubbleHost {
  readonly canvas: SlideCanvas;
  /** Holds the bubble, and the canvas that it lies over. */
  readonly workspace: HTMLElement;
  /** What the bubble shows for the selection, or undefined while there is no bubble. */
  contents(): BubbleContents | undefined;
  colorPicker(): ColorPicker;
  /** The height of the toolbar at the foot of the canvas. */
  dockHeight(): number;
  /** What lies over the canvas besides the toolbar, such as a notice. The bubble stays clear of it. */
  covers(): readonly Element[];
}

/** A control on the screen. */
interface Shown {
  control: BubbleControl;
  readonly button: HTMLButtonElement;
  /** Holds the color for the color picker. */
  input?: HTMLInputElement;
  /** What the button and the input show, to write only what changes: each write costs a new style of the bubble. */
  drawn: { face?: string | undefined; color?: string | undefined };
}

/**
 * How to place the bubble after a change. "again" is for another selection, a zoom or a scroll. "follow" is for text that
 * is typed: the bubble keeps its distance and its side. "stay" is for any other change, such as a larger font: the bubble
 * moves only when it would cover the selection or be far from it, and not while the person uses it.
 */
type Placing = "again" | "follow" | "stay";
const PLACINGS: readonly Placing[] = ["stay", "follow", "again"];

const MORE = "more";
const MORE_CONTROL: BubbleControl = { id: MORE, label: "そのほか", keys: "objectMenu", face: { icon: "more" } };

const LETTERS = {
  bold: ["B", { fontWeight: "700" }],
  italic: ["I", { fontStyle: "italic", fontFamily: "Georgia, serif" }],
  underline: ["U", { textDecoration: "underline" }],
  color: ["A", {}],
} as const;

export class SelectionBubble {
  readonly element: HTMLElement;
  readonly #popover: HTMLElement;
  /** What a refill of the popover replaces. The color picker lies beside it. */
  readonly #fields: HTMLElement;
  /** The name, the keys and the state of the control that the keyboard is on, which a pointer reads in a tooltip. */
  readonly #tip: HTMLElement;
  readonly #h: BubbleHost;
  readonly #doc: Document;
  readonly #view: Window & typeof globalThis;

  readonly #controls = new Map<string, Shown>();
  /** The controls of each group, and the last ones, which show at any width. */
  #groups: { node: HTMLElement; ids: readonly string[] }[] = [];
  #last: readonly string[] = [];
  /** The control that Tab reaches. */
  #current: string | undefined;

  /**
   * For the faces that the controls had then: the width with all of them, where each of them ends, and what comes after them
   * once some are in そのほか.
   */
  #measured: { key: string; all: number; ends: number[][]; rest: number } | undefined;
  #folded: string[][] = [];

  #open: { id: string; anchor: HTMLElement } | undefined;
  /** The field of the popover whose value is not applied yet. */
  #typing: HTMLElement | null = null;
  #refillOwed = false;

  /** What the bubble was last shown for. */
  #subject: { selection: string; zoom: number; mode: string; typed: number | undefined } | undefined;
  #place: BubblePlace | undefined;
  /** The frame of the selection when the bubble was last placed or left where it was. */
  #frame: Box | undefined;
  #placing: Placing | undefined;
  #animationFrame: number | undefined;
  #pressing = false;
  #hovered = false;
  /** A change left the bubble where it is because the person used it. */
  #stayOwed = false;

  constructor(host: BubbleHost) {
    this.#h = host;
    this.#doc = host.workspace.ownerDocument;
    this.#view = this.#doc.defaultView!;
    this.element = this.#doc.createElement("div");
    this.element.className = "pg-bubble";
    this.element.setAttribute("role", "toolbar");
    this.element.setAttribute("aria-label", "選んだものの操作");
    this.element.hidden = true;
    this.#tip = this.#doc.createElement("div");
    this.#tip.className = "pg-bubble-tip";
    this.#tip.setAttribute("aria-hidden", "true");
    this.#tip.hidden = true;
    this.#popover = this.#doc.createElement("div");
    this.#popover.className = "pg-popover pg-bubble-popover";
    this.#popover.id = `pg-bubble-popover-${crypto.randomUUID()}`;
    this.#popover.setAttribute("popover", "manual");
    this.#popover.setAttribute("role", "dialog");
    this.#fields = this.#doc.createElement("div");
    this.#fields.className = "pg-bubble-fields";
    this.#popover.append(this.#fields);
    host.workspace.append(this.element, this.#popover);
    const { surface } = host.canvas.view.layout;

    // A press on the bubble leaves the focus where it is, so that the person goes on typing or moving the selection.
    this.element.addEventListener("mousedown", (event) => event.preventDefault());
    this.element.addEventListener("keydown", this.#key);
    this.element.addEventListener("focusout", () => {
      this.#tip.hidden = true;
      this.#settle();
    });
    for (const node of [this.element, this.#popover]) {
      // Only a pointer that moves uses the bubble. One at rest is over it when the bubble comes up below it.
      node.addEventListener("pointermove", () => {
        this.#hovered = true;
      });
      node.addEventListener("pointerleave", () => {
        this.#hovered = false;
        this.#settle();
      });
    }
    // Text that is edited takes the focus each time it is drawn, so also after a change that the person made here.
    for (const type of ["click", "change"])
      for (const node of [this.element, this.#popover]) {
        let active: Element | null = null;
        node.addEventListener(
          type,
          () => {
            active = this.#doc.activeElement;
          },
          true,
        );
        node.addEventListener(type, () => {
          if (node.contains(active) && surface.contains(this.#doc.activeElement)) (active as HTMLElement).focus({ preventScroll: true });
        });
      }
    this.#popover.addEventListener("keydown", this.#popoverKey);
    this.#fields.addEventListener("input", (event) => {
      const field = event.target as HTMLInputElement;
      this.#typing = field;
      if (field.hasAttribute("aria-invalid") && !fieldProblem(field)) showFieldProblem(field, undefined);
    });
    this.#fields.addEventListener("change", (event) => {
      this.#typing = null;
      showFieldProblem(event.target as HTMLInputElement, fieldProblem(event.target as HTMLInputElement));
      this.#refillLater();
    });
    this.#fields.addEventListener("focusout", () => {
      this.#typing = null;
      this.#later();
    });
    // A list inside the popover closed. The event does not bubble.
    this.#fields.addEventListener("toggle", () => this.#later(), true);

    // The bubble keeps its side while text is edited, also when typing scrolls the text into view.
    surface.addEventListener("scroll", () => this.#placeLater(host.canvas.state.mode.kind === "text" ? "follow" : "again"), {
      passive: true,
    });
    // The document has composed text only at its end. Until then the page alone shows it.
    surface.addEventListener("input", (event) => {
      if ((event as InputEvent).isComposing) this.#placeLater("follow");
    });
    surface.addEventListener("pointerdown", this.#press, true);
    for (const type of ["pointerup", "pointercancel"]) this.#doc.addEventListener(type, this.#release, true);
    this.#doc.addEventListener("pointerdown", this.#outside, true);
  }

  dispose(): void {
    if (this.#animationFrame !== undefined) this.#view.cancelAnimationFrame(this.#animationFrame);
    this.#animationFrame = undefined;
    for (const type of ["pointerup", "pointercancel"]) this.#doc.removeEventListener(type, this.#release, true);
    this.#doc.removeEventListener("pointerdown", this.#outside, true);
    this.element.remove();
    this.#popover.remove();
  }

  /** The keyboard goes to the bubble. Returns false when there is none. */
  focus(): boolean {
    if (this.element.hidden) return false;
    this.#focusControl(this.#current);
    return true;
  }

  /** Shows the bubble for the selection as it is now, or none. */
  update(): void {
    const { gesture, mode, selection, slideId, view } = this.#h.canvas.state;
    // After a drag the bubble comes back at the place that suits the selection now.
    if (gesture) this.#subject = undefined;
    const contents = this.#pressing || gesture !== null || mode.kind === "draw" ? undefined : this.#h.contents();
    if (!contents) {
      this.#hide();
      // The controls hold the document that they were made for.
      if (!selection.length) this.#clear();
      return;
    }
    this.#draw(contents);
    const before = this.#subject;
    const subject = { selection: JSON.stringify([slideId, selection]), zoom: view.zoom, mode: mode.kind, typed: contents.typed };
    this.#subject = subject;
    this.element.hidden = false;
    this.#refillLater();
    this.#placeLater(
      subject.selection !== before?.selection || subject.zoom !== before.zoom
        ? "again"
        : subject.mode !== before.mode || subject.typed !== before.typed
          ? "follow"
          : "stay",
    );
  }

  #hide(): void {
    if (this.element.hidden) return;
    const focused = this.#contains(this.#doc.activeElement);
    this.#closePopover();
    this.element.hidden = true;
    this.#hovered = false;
    if (focused) this.#leave();
  }

  #clear(): void {
    // The same element chosen again gets the place that suits it now.
    this.#subject = undefined;
    this.#controls.clear();
    this.#groups = [];
    this.#last = [];
    this.#folded = [];
    this.#current = undefined;
    this.element.replaceChildren(this.#tip);
  }

  #contains(node: Node | null): boolean {
    return this.element.contains(node) || this.#popover.contains(node);
  }

  /** The keyboard goes back to the text being edited, or to the slide. */
  #leave(): void {
    const { canvas } = this.#h;
    if (canvas.state.mode.kind === "text") canvas.text.focus();
    else canvas.focus();
  }

  readonly #press = (): void => {
    this.#pressing = true;
    this.#hide();
  };
  readonly #release = (): void => {
    if (!this.#pressing) return;
    this.#pressing = false;
    this.update();
  };

  // The controls

  #draw({ groups, last = MORE_CONTROL }: BubbleContents): void {
    const more = last === MORE_CONTROL ? [] : [MORE_CONTROL];
    const all = [...groups, [...more, last]];
    const ids = all.map((group) => group.map(({ id }) => id));
    for (const control of all.flat()) this.#drawControl(control);
    if (JSON.stringify(ids) === JSON.stringify([...this.#groups.map((group) => group.ids), this.#last])) return;

    const active = this.#doc.activeElement;
    const focused = this.element.contains(active);
    for (const [id, { button, input }] of this.#controls)
      if (!ids.some((group) => group.includes(id))) {
        button.remove();
        input?.remove();
        this.#controls.delete(id);
      }
    const nodes = ids.map((group) => {
      const node = this.#doc.createElement("div");
      node.className = "pg-bubble-group";
      for (const id of group) {
        const { button, input } = this.#controls.get(id)!;
        node.append(button, ...(input ? [input] : []));
      }
      return node;
    });
    this.element.replaceChildren(...nodes, this.#tip);
    this.#groups = ids.slice(0, -1).map((group, i) => ({ node: nodes[i]!, ids: group }));
    this.#last = ids.at(-1)!;
    this.#measured = undefined;
    this.#folded = [];
    if (!this.#current || !this.#controls.has(this.#current)) this.#setCurrent(ids[0]![0]!);
    if (focused) {
      const kept = [...this.#controls].find(([, { button }]) => button === active);
      this.#focusControl(kept?.[0] ?? this.#current);
    }
    if (this.#open && !this.#controls.has(this.#open.id)) this.#closePopover();
    const picker = this.#h.colorPicker();
    if (picker.target && !picker.target.isConnected) picker.close();
  }

  #drawControl(control: BubbleControl): void {
    const { id, label, state, keys, face, pressed, reason, color, popover, outlined } = control;
    let shown = this.#controls.get(id);
    if (!shown) {
      const button = this.#doc.createElement("button");
      button.type = "button";
      button.dataset.control = id;
      button.tabIndex = -1;
      button.classList.toggle("pg-bubble-outlined", outlined === true);
      button.addEventListener("click", (event) => this.#activate(id, button, event.detail === 0));
      button.addEventListener("dblclick", () => {
        const { reason, runTwice } = this.#controls.get(id)!.control;
        if (reason === undefined) runTwice?.();
      });
      shown = { control, button, drawn: {} };
      this.#controls.set(id, shown);
    }
    shown.control = control;
    const { button, drawn } = shown;
    const note = [state, reason].filter((text) => text !== undefined).join("。");
    const text = tooltip(this.#doc, note ? `${label}（${note}）` : label, keys);
    setAttribute(button, "aria-label", label);
    setAttribute(button, "title", text);
    // A screen reader hears the label in place of the value that the face shows.
    setAttribute(button, "aria-description", face.text === undefined || face.text === label ? undefined : `${face.text} ${note}`.trim());
    setAttribute(button, "aria-disabled", reason === undefined ? undefined : "true");
    setAttribute(button, "aria-pressed", pressed === undefined ? undefined : String(pressed));
    setAttribute(button, "aria-haspopup", id === MORE ? "menu" : popover || color ? "dialog" : undefined);
    if ((popover || color) && !button.hasAttribute("aria-expanded")) button.setAttribute("aria-expanded", "false");
    const nextFace = JSON.stringify([face, !!popover]);
    if (nextFace !== drawn.face) {
      drawn.face = nextFace;
      button.replaceChildren(...drawFace(this.#doc, face, !!popover));
    }
    if (color) this.#drawColor(shown, color);
  }

  /** Gives the field of the color picker the color of the document. */
  #drawColor(shown: Shown, color: BubbleColor): void {
    const { change, ...values } = color;
    const next = JSON.stringify(values);
    if (next === shown.drawn.color) return;
    shown.drawn.color = next;
    let { input } = shown;
    if (!input) {
      input = shown.input = this.#doc.createElement("input");
      input.type = "color";
      input.hidden = true;
      input.addEventListener("change", (event) => {
        const edit = colorEdit(event, event.target as HTMLInputElement);
        if (!edit) return;
        // The picker changed the field ahead of the document, which may refuse the change.
        shown.drawn.color = undefined;
        shown.control.color?.change(edit);
        if (shown.control.color) this.#drawColor(shown, shown.control.color);
      });
    }
    input.setAttribute("aria-label", color.label);
    input.value = color.hex;
    if (color.none !== undefined) input.dataset.colorNone = color.none;
    if (color.empty) input.dataset.empty = "true";
    else delete input.dataset.empty;
    delete input.dataset.mixed;
    enableColorAlpha(input, color.color);
    if (color.mixed) markColorMixed(input);
  }

  /** What a press of a control does. anchor is the button that shows for it. */
  #activate(id: string, anchor: HTMLElement, byKey: boolean): void {
    const shown = this.#controls.get(id);
    if (!shown || shown.control.reason !== undefined) return;
    const { control, input } = shown;
    if (id === MORE) this.#openMenu(anchor, byKey);
    else if (control.popover) {
      const open = this.#open?.id === id;
      this.#closePopover(open);
      if (!open) this.#openPopover(id, anchor);
    } else if (input) {
      const picker = this.#h.colorPicker();
      if (picker.target === input) picker.close(true);
      else picker.open(input, { control: anchor, place: (size) => this.#placeAt(anchor, size) });
    } else control.run?.();
  }

  /** The menu of a right click on the selection, after the controls that did not fit. */
  #openMenu(anchor: HTMLElement, byKey: boolean): void {
    const first = this.#folded.flatMap((ids): (MenuItem | null)[] => {
      const items = ids.map((id): MenuItem => {
        const { label, popover, color, reason } = this.#controls.get(id)!.control;
        return {
          label: popover || color ? `${label}…` : label,
          ...(reason !== undefined && { disabled: true, reason }),
          run: () => this.#activate(id, anchor, byKey),
        };
      });
      return items.length ? [...items, null] : [];
    });
    this.#h.canvas.menu.open((size) => this.#placeAt(anchor, size), { first, focus: byKey ? anchor : undefined, button: anchor });
  }

  // The keyboard

  /** The controls that show, in their order. */
  #shownIds(): string[] {
    return [...this.#groups.flatMap(({ ids }) => ids), ...this.#last].filter((id) => !this.#controls.get(id)!.button.hidden);
  }

  #setCurrent(id: string): void {
    this.#current = id;
    for (const [other, { button }] of this.#controls) button.tabIndex = other === id ? 0 : -1;
  }

  #focusControl(id: string | undefined): void {
    const ids = this.#shownIds();
    const next = id !== undefined && ids.includes(id) ? id : ids[0]!;
    this.#setCurrent(next);
    const { button } = this.#controls.get(next)!;
    button.focus({ preventScroll: true });
    this.#tip.textContent = button.title;
    this.#tip.hidden = false;
    this.#tip.style.left = `${button.offsetLeft}px`;
  }

  readonly #key = (event: KeyboardEvent): void => {
    if (event.isComposing || event.ctrlKey || event.metaKey || event.altKey) return;
    const ids = this.#shownIds();
    const id = [...this.#controls].find(([, { button }]) => button === event.target)?.[0];
    if (id === undefined) return;
    const index = ids.indexOf(id);
    const moves: Record<string, number> = { ArrowLeft: index - 1, ArrowRight: index + 1, Home: 0, End: ids.length - 1 };
    const next = moves[event.key];
    if (next !== undefined) this.#focusControl(ids[(next + ids.length) % ids.length]);
    else if (event.key === "Escape") this.#leave();
    else if (event.key === "ArrowDown") {
      const { control, button } = this.#controls.get(id)!;
      if (control.popover || control.color || id === MORE) this.#activate(id, button, true);
    } else if (event.key === "Enter" || event.key === " ") {
      // The button takes the key as a press. The slide would open the text of the selection.
      event.stopPropagation();
      return;
    } else if (event.key !== "ArrowUp") return;
    event.preventDefault();
    event.stopPropagation();
  };

  // The popover

  #openPopover(id: string, anchor: HTMLElement): void {
    this.#open = { id, anchor };
    this.#fill();
    this.#popover.setAttribute("aria-label", this.#controls.get(id)!.control.label);
    anchor.setAttribute("aria-expanded", "true");
    anchor.setAttribute("aria-controls", this.#popover.id);
    this.#popover.dataset.open = "true";
    this.#popover.showPopover?.();
    const { left, top } = this.#placeAt(anchor, this.#popover.getBoundingClientRect());
    this.#popover.style.left = `${Math.round(left)}px`;
    this.#popover.style.top = `${Math.round(top)}px`;
    const first =
      this.#fields.querySelector<HTMLElement>("input, textarea") ??
      this.#fields.querySelector<HTMLElement>('[aria-selected="true"], [aria-checked="true"]') ??
      this.#fields.querySelector<HTMLElement>("button:not([aria-disabled])");
    first?.focus({ preventScroll: true });
    if (first instanceof this.#view.HTMLInputElement && first.type === "number") first.select();
  }

  /** back gives the focus to the button that opened the popover. */
  #closePopover(back = false): void {
    if (!this.#open) return;
    // A field that is left applies its value, but not once it is hidden.
    if (this.#fields.contains(this.#doc.activeElement)) (this.#doc.activeElement as HTMLElement).blur();
    const { anchor } = this.#open;
    this.#open = undefined;
    this.#typing = null;
    this.#refillOwed = false;
    const picker = this.#h.colorPicker();
    if (picker.target && this.#fields.contains(picker.target)) picker.close();
    anchor.setAttribute("aria-expanded", "false");
    anchor.removeAttribute("aria-controls");
    delete this.#popover.dataset.open;
    this.#popover.hidePopover?.();
    this.#fields.replaceChildren();
    if (back) this.#focusControl(anchor.dataset.control);
    this.#settle();
  }

  #fill(): void {
    const { popover } = this.#controls.get(this.#open!.id)!.control;
    this.#fields.replaceChildren();
    popover?.(this.#fields, () => this.#closePopover(this.#popover.contains(this.#doc.activeElement)));
  }

  /** Fills the popover again before the next frame, once the event that changed the value has moved the focus on. */
  #refillLater(): void {
    if (!this.#open) return;
    this.#refillOwed = true;
    this.#later();
  }

  /** Shows the values that the document has now. The control that the person was on keeps the focus. */
  #refill(): void {
    if (!this.#open || !this.#refillOwed) return;
    // A list or a drag of the opacity goes on, a value is not applied yet, or a field says why it cannot be.
    if (this.#typing || this.#fields.querySelector('[role="combobox"][aria-expanded="true"], [aria-invalid]')) return;
    this.#refillOwed = false;
    const picker = this.#h.colorPicker();
    const coloring = picker.target && this.#fields.contains(picker.target);
    const active = placeOf(this.#fields, this.#doc.activeElement),
      colored = placeOf(this.#fields, picker.target);
    this.#fill();
    const places = controlPlaces(this.#fields);
    if (coloring) picker.follow(colored === undefined ? undefined : (places.get(colored) as HTMLInputElement | undefined));
    const next = active === undefined ? undefined : places.get(active);
    next?.focus({ preventScroll: true });
    if (next instanceof this.#view.HTMLInputElement && next.type === "number") next.select();
  }

  readonly #popoverKey = (event: KeyboardEvent): void => {
    // The slide would take an arrow or Delete for the selection. Undo and the like go on to the editor.
    if (!event.ctrlKey && !event.metaKey && !event.altKey) event.stopPropagation();
    const field = this.#typing;
    if (event.key === "Tab" && field) {
      // The value applies before the focus moves on, since a change on the way would keep it from moving.
      field.blur();
      field.focus({ preventScroll: true });
    }
    if (event.key !== "Escape" || event.defaultPrevented || event.isComposing) return;
    event.preventDefault();
    this.#closePopover(true);
  };

  readonly #outside = ({ target }: PointerEvent): void => {
    if (this.#open && !this.#popover.contains(target as Node) && !this.#open.anchor.contains(target as Node)) this.#closePopover();
  };

  // The place

  /** Where a popover, a menu or the color picker of a size goes for a control of the bubble. */
  #placeAt(anchor: HTMLElement, { width, height }: Size): { left: number; top: number } {
    const { innerWidth: right, innerHeight: bottom } = this.#view;
    return placePopover(
      { width, height },
      {
        button: anchor.getBoundingClientRect(),
        bubble: this.element.getBoundingClientRect(),
        frame: this.#h.canvas.view.selectionRects()?.shown,
        area: { left: 0, top: 0, right, bottom },
      },
    );
  }

  /** What lies over the canvas changed, such as a notice that came. */
  surroundingsChanged(): void {
    this.#placeLater("stay");
  }

  #settle(): void {
    if (this.#stayOwed) this.#placeLater("stay");
  }

  /**
   * The place needs the layout of the slide. Reading it on each key press would lay out a whole slide of many elements
   * several times for one frame, so it waits for the next frame.
   */
  #placeLater(placing: Placing): void {
    if (this.element.hidden) return;
    if (!this.#placing || PLACINGS.indexOf(placing) > PLACINGS.indexOf(this.#placing)) this.#placing = placing;
    this.#later();
  }

  #later(): void {
    this.#animationFrame ??= this.#view.requestAnimationFrame(() => {
      this.#animationFrame = undefined;
      this.#refill();
      const placing = this.#placing;
      this.#placing = undefined;
      if (placing && !this.element.hidden) this.#placeNow(placing);
    });
  }

  #placeNow(placing: Placing): void {
    const rects = this.#h.canvas.view.selectionRects();
    if (!rects) return;
    const { layout } = this.#h.canvas.view;
    const view = layout.surface.getBoundingClientRect();
    this.#fold(view.width);
    const { width, height } = this.element.getBoundingClientRect();
    const around: BubbleSurroundings = {
      ...rects,
      covers: this.#h
        .covers()
        .map((node) => node.getBoundingClientRect())
        .filter((box) => box.width > 0 && box.height > 0),
      area: { left: view.left, top: view.top, right: view.right, bottom: view.bottom - this.#h.dockHeight() },
    };
    const place = this.#place;
    this.#stayOwed = false;
    if (placing === "stay" && place && this.#frame) {
      if (staysPlaced(place, { width, height }, around, this.#frame)) {
        this.#frame = rects.frame;
        return;
      }
      // It moves once the person is done with it.
      this.#stayOwed = this.#hovered || !!this.#open || this.#contains(this.#doc.activeElement);
      if (this.#stayOwed) return;
    }
    this.#frame = rects.frame;
    this.#place = placeBubble({ width, height }, around, placing === "again" ? undefined : place?.side);
    this.element.dataset.side = this.#place.side;
    // Whole pixels keep the icons sharp.
    const space = this.#h.workspace.getBoundingClientRect();
    this.element.style.left = `${Math.round(this.#place.left) - space.left}px`;
    this.element.style.top = `${Math.round(this.#place.top) - space.top}px`;
  }

  /** Leaves the last groups out where they do not fit, for そのほか to hold. Measures the controls only when they look new. */
  #fold(available: number): void {
    const button = (id: string) => this.#controls.get(id)!.button;
    /** Whether そのほか shows only for what does not fit. */
    const spare = this.#last.length > 1;
    const show = (counts: readonly number[]) => {
      this.#folded = this.#groups.map(({ ids, node }, i) => {
        node.hidden = counts[i] === 0;
        for (const [n, id] of ids.entries()) button(id).hidden = n >= counts[i]!;
        return ids.slice(counts[i]);
      });
      button(MORE).hidden = spare && this.#folded.every((group) => !group.length);
      if (this.#current && button(this.#current).hidden) this.#setCurrent(this.#shownIds()[0]!);
    };
    const all = this.#groups.map(({ ids }) => ids.length);
    const key = [...this.#controls.values()].map(({ drawn }) => drawn.face).join("\n");
    if (this.#measured?.key !== key) {
      show(all);
      button(MORE).hidden = false;
      const box = this.element.getBoundingClientRect();
      const boxes = [...this.#groups.map(({ ids }) => ids), this.#last].map((ids) => ids.map((id) => button(id).getBoundingClientRect()));
      const between = boxes.slice(1).map((group, i) => group[0]!.left - boxes[i]!.at(-1)!.right);
      const ends = boxes.slice(0, -1).map((group) => group.map(({ right }) => right - box.left));
      const last = ends.at(-1)?.at(-1) ?? 0;
      const more = spare ? button(MORE).getBoundingClientRect().width : 0;
      // A folded format brush leaves a separator before そのほか, which has none beside it.
      this.#measured = { key, ends, all: box.width - more, rest: box.width - last + Math.max(...between) - (between.at(-1) ?? 0) };
    }
    const measured = this.#measured!;
    const width = available - 2 * EDGE_GAP;
    // Without a size, as in a hidden page, everything shows.
    show(!available || measured.all <= width ? all : shownControls(measured.ends, measured.rest, width));
  }
}

function setAttribute(node: Element, name: string, value: string | undefined): void {
  if (value === undefined) node.removeAttribute(name);
  else if (node.getAttribute(name) !== value) node.setAttribute(name, value);
}

function drawFace(doc: Document, face: BubbleFace, opens: boolean): Node[] {
  const span = (className: string, text = "") => {
    const node = doc.createElement("span");
    node.className = className;
    node.textContent = text;
    return node;
  };
  const nodes: Node[] = [];
  if (face.icon) nodes.push(isPropertyIcon(face.icon) ? propertyIcon(doc, face.icon) : icon(doc, face.icon));
  if (face.letter) {
    const [letter, style] = LETTERS[face.letter];
    nodes.push(glyph(doc, letter, style));
  }
  if (face.bar !== undefined) {
    const bar = span("pg-bubble-color-bar");
    if (face.bar === null) bar.dataset.mixed = "true";
    else bar.style.background = face.bar;
    nodes.push(bar);
  }
  if (face.swatch) {
    const { paint, ring } = face.swatch;
    const swatch = span("pg-bubble-swatch");
    if (ring) swatch.dataset.ring = "true";
    if (paint === null) swatch.dataset.none = "true";
    else {
      const color = span("pg-bubble-paint");
      color.style.background = paint;
      swatch.append(color);
    }
    nodes.push(swatch);
  }
  if (face.text !== undefined) nodes.push(span("pg-bubble-text", face.text));
  if (opens && !face.swatch) {
    const chevron = propertyIcon(doc, "chevron");
    chevron.classList.add("pg-bubble-chevron");
    nodes.push(chevron);
  }
  return nodes;
}
