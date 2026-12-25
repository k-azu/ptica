// The settings of the slide that shows, and of the whole document.
import type { SlideCanvas } from "@ptica/canvas";
import { type Deck, resetMasterLayout, type Slide, setTheme, slideTheme, slideThemeOwner, type Theme } from "@ptica/core/engine";
import { DEFAULT_BACKGROUND, type FillTarget, fillField, sampleFill } from "./fill-properties.ts";
import type { GradientStopState } from "./gradient-fields.ts";
import { slideHeaderFooterFields } from "./header-footer.ts";
import { fieldChevron } from "./icon-controls.ts";
import { showsPageNumber, slidePageNumberFields } from "./page-numbering.ts";
import type { ApplyEdit } from "./property-edit.ts";
import { PropertyFields } from "./property-fields.ts";

interface LayoutActions {
  /** Opens the pictures of the layouts beside the control. */
  openLayouts(opener: HTMLElement): void;
  openMasters(): void;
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
  const used = deck.masterLayouts?.some((layout) => layout.id === slide.masterLayoutId);
  const links = fields.row("", () => {
    if (used) {
      const reset = fields.link("レイアウトの形に戻す", () => edit((deck) => resetMasterLayout(deck, slide.id), "レイアウトをリセット"));
      reset.title = "入力枠をレイアウトの位置・書式に戻す";
    }
    fields.link("マスターを編集", () => actions.openMasters());
  });
  links.classList.add("pg-row-links");
  if (!used) return;
  fields.check("hideMasterGraphics", "レイアウトの図形を隠す", !!slide.hideMasterGraphics);
  fields.onChange(() =>
    edit(
      () => [{ type: "setSlideProps", slideId: slide.id, props: { hideMasterGraphics: fields.checked("hideMasterGraphics") || null } }],
      "共通図形の表示",
    ),
  );
}

export function backgroundFields(
  parent: HTMLElement,
  canvas: SlideCanvas,
  deck: Deck,
  slide: Slide,
  stop: GradientStopState,
  edit: ApplyEdit,
): void {
  const target: FillTarget = {
    fill: slide.background,
    deck,
    gradients: canvas.editor.drawingCapabilities.gradients,
    // A slide always has a background.
    kinds: ["solid", "gradient", "pattern", "image"],
    initial: DEFAULT_BACKGROUND,
    css: sampleFill(canvas, deck, slide.background),
    stop,
    chooseImage: () =>
      canvas.images.chooseFill({ cx: deck.slideSize.cx, cy: deck.slideSize.cy }, (background) => [
        { type: "setSlideProps", slideId: slide.id, props: { background } },
      ]),
    apply: (change) =>
      edit((deck) => {
        const own = deck.slides.find(({ id }) => id === slide.id)?.background;
        const next = own && change(own, slide.id);
        return next && next !== own ? [{ type: "setSlideProps", slideId: slide.id, props: { background: next } }] : [];
      }, "背景の変更"),
  };
  fillField(new PropertyFields(parent), "背景の色", target, { caption: "色" });
}

export const visibilitySummary = (deck: Deck, slide: Slide): string | undefined =>
  slide.hidden ? "発表で飛ばす" : showsPageNumber(deck, deck.slides.indexOf(slide)) ? "ページ番号" : undefined;

/** What the slide shows of the document, and whether a presentation shows the slide. */
export function visibilityFields(parent: HTMLElement, deck: Deck, slide: Slide, edit: ApplyEdit, openDocument: () => void): void {
  slidePageNumberFields(parent, deck, slide.id, edit, openDocument);
  slideHeaderFooterFields(parent, deck, slide.id, edit);
  const fields = new PropertyFields(parent);
  fields.check("hidden", "発表で飛ばす", !!slide.hidden);
  fields.onChange(() =>
    edit(
      () => [{ type: "setSlideProps", slideId: slide.id, props: { hidden: fields.checked("hidden") || null } }],
      "発表で飛ばすスライドの変更",
    ),
  );
}

/** The theme that the document scope edits: that of the master of the slide that shows, with the name of a master of its own. */
export function documentTheme(
  deck: Deck,
  slide: Slide | undefined,
  edit: ApplyEdit,
): { theme: Theme; owner: string | undefined; apply(change: (theme: Theme) => Theme): void } {
  const owner = slide && slideThemeOwner(deck, slide);
  return {
    theme: slide ? slideTheme(deck, slide) : deck.theme,
    owner: owner && deck.masters?.find(({ id }) => id === owner)?.name,
    apply: (change) =>
      edit((deck) => {
        const theme = owner ? deck.masters?.find(({ id }) => id === owner)?.theme : deck.theme;
        return theme ? setTheme(deck, change(theme), owner) : [];
      }, "配色・フォントの変更"),
  };
}
