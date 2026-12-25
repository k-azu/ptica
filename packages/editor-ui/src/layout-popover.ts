// The window beside a control where a person chooses a layout by its picture, for a new slide or for the selected ones.
import type { SlideCanvas } from "@ptica/canvas";
import type { Deck, MasterLayout } from "@ptica/core/app-api";
import type { RenderSdk } from "@ptica/sdk/render";
import { choiceGrid } from "./choice-grid.ts";
import { propertyIcon } from "./icon-controls.ts";
import { LayoutPreviews } from "./layout-preview.ts";
import { type PlacePopover, Popover } from "./popover.ts";
import type { SlideCommands } from "./slide-commands.ts";

const PICTURE = 148;
/** Three pictures in a row, or two smaller ones where the window has no room for three. */
const WIDE = 540;
const SMALL_PICTURE = 120;

export interface LayoutChoice {
  readonly opener: HTMLElement;
  /** Where the window goes when the opener is not what the person pressed, as after a menu. */
  readonly place?: PlacePopover;
  /** Gets the focus once a layout is chosen. Default: the opener. */
  focus?(): void;
}

interface Host {
  readonly sdk: RenderSdk;
  readonly canvas: SlideCanvas;
  readonly commands: SlideCommands;
  /** Edits a layout in the place of the slide. */
  editDesign(id: string): void;
}

export class LayoutPopover {
  readonly #host: Host;
  #open: { readonly popover: Popover; readonly slides: readonly string[]; draw(): void } | undefined;
  /** What the pictures show, so that they are drawn again only for a change of it. */
  #drawn: readonly unknown[] = [];

  constructor(host: Host) {
    this.#host = host;
  }

  /** Lets the person choose the layout of a new slide after the one that shows. */
  add(choice: LayoutChoice): void {
    this.#toggle("レイアウトから追加", choice, (layoutId) => this.#host.commands.add(layoutId));
  }

  /** Lets the person choose another layout for the slides that are selected now. */
  change(choice: LayoutChoice): void {
    const { commands } = this.#host;
    const ids = commands.selected;
    const label = ids.length > 1 ? `${ids.length}枚のレイアウトを変更` : "レイアウトを変更";
    this.#toggle(label, choice, (layoutId) => commands.setLayout(layoutId, ids));
  }

  /** The canvas shows something else now. */
  update(): void {
    if (!this.#open) return;
    const { slides, popover, draw } = this.#open;
    const { selected } = this.#host.commands;
    // The window speaks of the slides that were selected when it opened.
    if (slides.join() !== selected.join()) popover.close();
    else if (this.#shown().some((value, i) => value !== this.#drawn[i])) draw();
  }

  close(): void {
    this.#open?.popover.close();
  }

  #shown(): readonly unknown[] {
    const { masters, masterLayouts, theme } = this.#host.canvas.editor.deck;
    return [masters, masterLayouts, theme, this.#host.commands.layout()];
  }

  #toggle(label: string, { opener, place, focus }: LayoutChoice, choose: (layoutId: string) => void): void {
    const before = this.#open?.popover;
    before?.close(true);
    if (before && before.opener === opener && !place) return;
    const { sdk, canvas, commands } = this.#host;
    const doc = opener.ownerDocument;
    const wide = doc.defaultView!.innerWidth >= WIDE;
    const previews = new LayoutPreviews(sdk, doc, wide ? PICTURE : SMALL_PICTURE);
    const popover = new Popover(opener, {
      label,
      role: "dialog",
      className: "pg-layout-popover",
      ...(place && { place, loose: true }),
      onClose: () => {
        previews.dispose();
        this.#open = undefined;
      },
    });
    const draw = () => {
      const { deck } = canvas.editor;
      const focused = (doc.activeElement as HTMLElement | null)?.dataset.layoutId;
      this.#drawn = this.#shown();
      previews.dispose();
      const title = doc.createElement("h2");
      title.textContent = label;
      const { resolveAssetUrl = () => "" } = canvas.view.renderOptions();
      const current = commands.layout();
      const cell = (layout: MasterLayout) => ({
        label: layout.name,
        checked: layout.id === current,
        dress: (button: HTMLButtonElement) => {
          button.dataset.layoutId = layout.id;
          const name = doc.createElement("span");
          name.textContent = layout.name;
          button.append(previews.draw(deck, layout, resolveAssetUrl), name);
          if (layout.id !== current) return;
          const mark = doc.createElement("span");
          mark.className = "pg-layout-current";
          mark.textContent = "今のレイアウト";
          button.append(mark);
        },
        choose: () => {
          popover.close(!focus);
          choose(layout.id);
          focus?.();
        },
      });
      const layouts = layoutsByMaster(deck);
      const groups = layouts.flatMap(({ name, layouts: own }) => {
        const grid = choiceGrid(doc, name, wide ? 3 : 2, own.map(cell));
        if (layouts.length < 2) return [grid];
        const heading = doc.createElement("h3");
        heading.textContent = name;
        return [heading, grid];
      });
      const none = doc.createElement("p");
      none.textContent = "この文書にはレイアウトがありません。右のパネルの「文書」で、マスターを足せます。";
      const edit = doc.createElement("button");
      edit.type = "button";
      edit.className = "pg-popover-row";
      edit.append(propertyIcon(doc, "edit"), doc.createTextNode("レイアウトを編集"));
      const edited = current ?? deck.masterLayouts?.[0]?.id;
      edit.onclick = () => {
        popover.close();
        if (edited !== undefined) this.#host.editDesign(edited);
      };
      popover.element.replaceChildren(title, ...(groups.length ? [...groups, edit] : [none]));
      popover.position();
      const cells = [...popover.element.querySelectorAll<HTMLElement>("[data-layout-id]")];
      const next = cells.find(({ dataset }) => dataset.layoutId === focused) ?? cells.find(({ tabIndex }) => tabIndex === 0);
      next?.focus({ preventScroll: true });
      next?.scrollIntoView?.({ block: "nearest" });
    };
    this.#open = { popover, slides: commands.selected, draw };
    draw();
  }
}

function layoutsByMaster({ masters = [], masterLayouts = [] }: Deck): { name: string; layouts: MasterLayout[] }[] {
  return masters
    .map(({ id, name }) => ({ name, layouts: masterLayouts.filter(({ masterId }) => masterId === id) }))
    .filter(({ layouts }) => layouts.length > 0);
}
