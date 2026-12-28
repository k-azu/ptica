// The settings of the slide that shows, and of the whole document.
import type { SlideCanvas } from "@ptica/canvas";
import {
  type Deck,
  type Fill,
  findSurface,
  isSlide,
  type Operation,
  resetMasterLayout,
  type Slide,
  type Surface,
  setTheme,
  slideTheme,
  slideThemeOwner,
  surfaceMaster,
  type Theme,
  upsertMasterLayout,
  upsertSlideMaster,
} from "@ptica/core/engine";
import { DEFAULT_BACKGROUND, type FillTarget, fillField, sampleFill } from "./fill-properties.ts";
import type { GradientStopState } from "./gradient-fields.ts";
import { slideHeaderFooterFields } from "./header-footer.ts";
import { fieldChevron } from "./icon-controls.ts";
import { showsPageNumber, slidePageNumberFields } from "./page-numbering.ts";
import type { ApplyEdit } from "./property-edit.ts";
import { PropertyFields } from "./property-fields.ts";
import { HIDE_SLIDES, SHOW_SLIDES } from "./slide-commands.ts";

interface LayoutActions {
  /** Opens the pictures of the layouts beside the control. */
  openLayouts(opener: HTMLElement): void;
  /** Edits a layout or a master in the place of the slide. */
  editDesign(id: string): void;
}

export const layoutName = (deck: Deck, slide: Slide): string =>
  deck.masterLayouts?.find((layout) => layout.id === slide.masterLayoutId)?.name ?? "白紙（レイアウトなし）";

export function layoutFields(parent: HTMLElement, deck: Deck, slide: Slide, edit: ApplyEdit, actions: LayoutActions): void {
  const doc = parent.ownerDocument;
  const fields = new PropertyFields(parent);
  const name = layoutName(deck, slide);
  if (deck.masterLayouts?.length) {
    // It looks like a field, and opens the gallery of the layouts.
    const choose: HTMLButtonElement = fields.button(name, () => actions.openLayouts(choose));
    choose.className = "pg-select-button";
    choose.setAttribute("aria-label", "レイアウトを変更");
    choose.title = "レイアウトを変更";
    choose.append(fieldChevron(doc));
  } else {
    const note = doc.createElement("p");
    note.className = "pg-field-status";
    note.textContent = name;
    fields.append(note);
  }
  const used = deck.masterLayouts?.find((layout) => layout.id === slide.masterLayoutId);
  if (!used) return;
  const links = fields.row("", () => {
    const reset = fields.link("レイアウトの形に戻す", () => edit((deck) => resetMasterLayout(deck, slide.id), "レイアウトの形に戻す"));
    reset.title = "入力枠をレイアウトの位置・書式に戻す";
    fields.link("レイアウトを編集", () => actions.editDesign(used.id));
  });
  links.classList.add("pg-row-links");
  fields.check("hideMasterGraphics", "レイアウトの図形を隠す", !!slide.hideMasterGraphics);
  fields.onChange(() =>
    edit(
      () => [{ type: "setSlideProps", slideId: slide.id, props: { hideMasterGraphics: fields.checked("hideMasterGraphics") || null } }],
      "レイアウトの図形の表示",
    ),
  );
}

function setBackground(deck: Deck, id: string, background: Fill): Operation[] {
  const surface = findSurface(deck, id);
  if (!surface) return [];
  if (isSlide(surface)) return [{ type: "setSlideProps", slideId: id, props: { background } }];
  const next = { ...surface, background };
  return "masterId" in next ? upsertMasterLayout(deck, next) : upsertSlideMaster(deck, next);
}

/** The background of a slide, a layout or a master. */
export function backgroundFields(
  parent: HTMLElement,
  canvas: SlideCanvas,
  deck: Deck,
  surface: Surface,
  stop: GradientStopState,
  edit: ApplyEdit,
): void {
  const target: FillTarget = {
    fill: surface.background,
    deck,
    gradients: canvas.editor.drawingCapabilities.gradients,
    // A slide always has a background.
    kinds: ["solid", "gradient", "pattern", "image"],
    initial: DEFAULT_BACKGROUND,
    css: sampleFill(canvas, deck, surface.background),
    stop,
    chooseImage: () =>
      canvas.images.chooseFill({ cx: deck.slideSize.cx, cy: deck.slideSize.cy }, (background) =>
        setBackground(canvas.editor.deck, surface.id, background),
      ),
    apply: (change) =>
      edit((deck) => {
        const own = findSurface(deck, surface.id)?.background;
        const next = own && change(own, surface.id);
        return next && next !== own ? setBackground(deck, surface.id, next) : [];
      }, "背景の変更"),
  };
  fillField(new PropertyFields(parent), "背景の色", target, { caption: "色" });
}

export const visibilitySummary = (deck: Deck, slide: Slide): string | undefined =>
  slide.hidden ? "非表示" : showsPageNumber(deck, deck.slides.indexOf(slide)) ? "ページ番号" : undefined;

/** What the slide shows of the document, and whether a presentation shows the slide. */
export function visibilityFields(parent: HTMLElement, deck: Deck, slide: Slide, edit: ApplyEdit, openDocument: () => void): void {
  slidePageNumberFields(parent, deck, slide.id, edit, openDocument);
  slideHeaderFooterFields(parent, deck, slide.id, edit);
  const fields = new PropertyFields(parent);
  fields.check("hidden", "このスライドを非表示", !!slide.hidden);
  fields.onChange(() =>
    edit(
      () => [{ type: "setSlideProps", slideId: slide.id, props: { hidden: fields.checked("hidden") || null } }],
      slide.hidden ? SHOW_SLIDES : HIDE_SLIDES,
    ),
  );
}

/** The theme that what shows has: that of its master, with the name of a master that has one of its own, or the document's. */
export function documentTheme(
  deck: Deck,
  surface: Surface | undefined,
  edit: ApplyEdit,
): { theme: Theme; owner: string | undefined; apply(change: (theme: Theme) => Theme): void } {
  // A master that shows gets a theme of its own with its first change, so that the document and the other masters keep theirs.
  const owner = surface && (isSlide(surface) ? slideThemeOwner(deck, surface) : surfaceMaster(deck, surface)?.id);
  return {
    theme: surface ? slideTheme(deck, surface) : deck.theme,
    owner: owner && deck.masters?.find(({ id }) => id === owner)?.name,
    apply: (change) =>
      edit((deck) => {
        const master = deck.masters?.find(({ id }) => id === owner);
        return owner && !master ? [] : setTheme(deck, change(master?.theme ?? deck.theme), owner);
      }, "配色・フォントの変更"),
  };
}
