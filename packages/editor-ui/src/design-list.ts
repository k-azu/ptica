// The list of the masters, each with its layouts under it, in the place of the slide list while one of them is edited.
import { ContextMenu, canvasKeys, type SlideCanvas } from "@ptica/canvas";
import type { Deck } from "@ptica/core/app-api";
import { designSurfaces } from "@ptica/core/engine";
import { CurrentInView } from "./current-in-view.ts";
import { type Design, type DesignCommands, isLayout } from "./design-commands.ts";
import { designItems } from "./design-menu.ts";
import type { EditorShell } from "./editor-shell.ts";
import { menuOnHold } from "./menu-on-hold.ts";
import { NameField } from "./name-field.ts";
import { slideListKeys } from "./slide-menu.ts";
import { Thumbnails } from "./thumbnails.ts";

interface DesignListHost {
  readonly canvas: SlideCanvas;
  readonly commands: DesignCommands;
  readonly root: HTMLElement;
  readonly shell: EditorShell;
  readonly translate?: ((text: string) => string) | undefined;
}

interface Row {
  readonly element: HTMLElement;
  readonly button: HTMLButtonElement;
  readonly name: HTMLElement;
  state: string;
}

export class DesignList {
  readonly element: HTMLElement;
  readonly #host: DesignListHost;
  readonly #doc: Document;
  readonly #menu: ContextMenu;
  readonly #pictures: Thumbnails;
  readonly #inView: CurrentInView;
  readonly #rows = new Map<string, Row>();
  #current: string | undefined;
  #naming: NameField | undefined;

  constructor(host: DesignListHost) {
    this.#host = host;
    this.#doc = host.root.ownerDocument;
    this.#menu = new ContextMenu(host.root, host.translate);
    this.element = this.#doc.createElement("nav");
    this.element.className = "pg-designs";
    this.element.tabIndex = 0;
    this.element.setAttribute("aria-label", "マスターとレイアウトのサムネイル");
    this.element.hidden = true;
    this.element.addEventListener("focusin", () => {
      if (!host.canvas.state.busy) host.canvas.exitMode("text");
    });
    this.element.addEventListener("contextmenu", (event) => {
      const row = this.#rowOf(event.target as Element);
      if (!row) return;
      event.preventDefault();
      event.stopPropagation();
      this.#openMenu(row, { x: event.clientX, y: event.clientY });
    });
    menuOnHold(this.element);
    this.#pictures = new Thumbnails({ canvas: host.canvas, surfaces: designSurfaces, current: () => this.#current });
    this.#inView = new CurrentInView(this.element, () => this.#rows.get(this.#current ?? "")?.element);
  }

  /** Shows the masters and layouts of the document. `changed` says that what is on them may be another one. */
  update(deck: Deck, changed: boolean): void {
    const { canvas, shell } = this.#host;
    const designs = designSurfaces(deck);
    const { slideId } = canvas.state;
    shell.updateMarkers(
      designs.map((design) => ({ id: design.id, name: nameOf(design, deck) })),
      designs.findIndex(({ id }) => id === slideId),
      (index) => {
        const design = designSurfaces(canvas.editor.deck)[index];
        if (design) canvas.openDesign(design.id);
      },
    );
    const ids = new Set(designs.map(({ id }) => id));
    for (const [id, { element }] of this.#rows) {
      if (ids.has(id)) continue;
      this.#pictures.remove(id);
      element.remove();
      this.#rows.delete(id);
    }
    for (const [i, design] of designs.entries()) {
      const row = this.#rows.get(design.id) ?? this.#row(design, deck);
      const current = design.id === slideId;
      const state = `${current}|${nameOf(design, deck)}`;
      if (row.state !== state) {
        row.state = state;
        row.name.textContent = design.name;
        row.button.setAttribute("aria-label", nameOf(design, deck));
        row.button.setAttribute("aria-current", String(current));
        row.element.toggleAttribute("data-default", design.id === deck.defaultMasterLayoutId);
      }
      if (this.element.children[i] !== row.element) this.element.insertBefore(row.element, this.element.children[i] ?? null);
    }
    const moved = slideId !== this.#current;
    this.#current = slideId ?? undefined;
    this.#pictures.update(changed);
    if (moved) this.#inView.moved();
  }

  /** Forgets the pictures, as when the slides show again or another document opens. */
  clear(): void {
    this.#naming?.close();
    this.#menu.close(false);
    this.#pictures.clear();
    this.#rows.clear();
    this.#current = undefined;
    this.element.replaceChildren();
  }

  /** Gives the keyboard to the one that shows. */
  focus(): void {
    (this.#rows.get(this.#host.canvas.state.slideId ?? "")?.button ?? this.element).focus({ preventScroll: true });
  }

  /** Whether the key was pressed in the list. */
  handleKey(event: KeyboardEvent): boolean {
    const target = event.target as Element;
    if (this.element.hidden || !this.element.contains(target)) return false;
    if (target.matches("input") || event.isComposing || event.keyCode === 229 || this.#host.canvas.state.busy) return true;
    if (!this.#runKey(event)) return false;
    event.preventDefault();
    event.stopPropagation();
    return true;
  }

  dispose(): void {
    this.clear();
    this.#inView.dispose();
    this.#pictures.dispose();
    this.#menu.dispose();
  }

  #row(design: Design, deck: Deck): Row {
    const el = (tag: "div" | "span", className: string) => Object.assign(this.#doc.createElement(tag), { className });
    const { canvas } = this.#host;
    const element = el("div", "pg-design");
    element.dataset.designId = design.id;
    element.toggleAttribute("data-layout", isLayout(design));
    const button = this.#doc.createElement("button");
    button.type = "button";
    button.className = "pg-thumb";
    const name = el("span", "pg-design-name");
    const mark = el("span", "pg-design-default");
    mark.textContent = "既定";
    const caption = el("span", "pg-design-caption");
    caption.append(name, mark);
    button.append(this.#pictures.create(design.id, deck.slideSize), caption);
    button.addEventListener("click", () => canvas.openDesign(design.id));
    button.addEventListener("dblclick", (event) => {
      if (caption.contains(event.target as Node)) this.#rename(design.id);
    });
    element.append(button);
    const row = { element, button, name, state: "" };
    this.#rows.set(design.id, row);
    return row;
  }

  #rowOf(node: Element): string | undefined {
    if (node.matches("input")) return undefined;
    return node.closest<HTMLElement>(".pg-design")?.dataset.designId;
  }

  #runKey(event: KeyboardEvent): boolean {
    const { canvas, commands } = this.#host;
    const own = slideListKeys.find(event);
    const shared = canvasKeys.find(event);
    const { shown } = commands;
    if (shared === "undo") canvas.undo();
    else if (shared === "redo") canvas.redo();
    else if (!shown) return false;
    else if (own === "select") {
      const designs = designSurfaces(canvas.editor.deck);
      const next = designs[designs.findIndex(({ id }) => id === shown.id) + (event.key === "ArrowUp" ? -1 : 1)];
      if (next) canvas.openDesign(next.id);
    } else if (own === "rename") {
      this.#rename(shown.id);
      return true;
    } else if (shared === "objectMenu") {
      const { left, top } = this.#rows.get(shown.id)!.button.getBoundingClientRect();
      this.#openMenu(shown.id, { x: left + 16, y: top + 16 });
      return true;
    } else if (shared === "delete") commands.delete(shown.id);
    else if (isLayout(shown) && shared === "duplicate") commands.duplicate(shown.id);
    else if (isLayout(shown) && own === "previous") commands.move(shown.id, -1);
    else if (isLayout(shown) && own === "next") commands.move(shown.id, 1);
    else return false;
    this.focus();
    return true;
  }

  /** The menu is of the one under the pointer, which shows then. */
  #openMenu(id: string, at: { x: number; y: number }): void {
    const { canvas, commands } = this.#host;
    if (!canvas.canExecute("edit")) return;
    canvas.openDesign(id);
    const design = commands.find(id);
    if (!design) return;
    const items = designItems({
      deck: canvas.editor.deck,
      commands,
      platform: this.#doc.defaultView!.navigator.platform,
      design,
      rename: () => this.#rename(id),
      focus: () => this.focus(),
    });
    this.#menu.open(items, at, this.#rows.get(id)!.button, isLayout(design) ? "レイアウトの操作" : "マスターの操作");
  }

  #rename(id: string): void {
    const { canvas, commands } = this.#host;
    const design = commands.find(id);
    const row = this.#rows.get(id);
    if (!design || !row || !canvas.canExecute("edit")) return;
    this.#naming?.close();
    const field = new NameField(this.#doc, {
      label: isLayout(design) ? "レイアウト名" : "マスター名",
      value: design.name,
      take: (name) => commands.rename(id, name),
      closed: (keyboard) => {
        row.element.removeAttribute("data-naming");
        this.#naming = undefined;
        if (keyboard) this.focus();
      },
    });
    this.#naming = field;
    row.element.dataset.naming = "";
    row.element.append(field.element);
    field.start();
  }
}

function nameOf(design: Design, deck: Deck): string {
  if (!isLayout(design)) return `マスター「${design.name}」`;
  return `レイアウト「${design.name}」${design.id === deck.defaultMasterLayoutId ? "（既定）" : ""}`;
}
