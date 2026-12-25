// The menus of the slide list, as data: one for the selected slides, and one for a section.
import { COMMAND_NAMES, canvasKeys, KeyTable, type MenuItem } from "@ptica/canvas";
import { allSlidesHidden, canResetSlideLayouts, type Deck } from "@ptica/core/engine";
import type { SlideCommands, SlideMove } from "./slide-commands.ts";

/** The keys that only the slide list has. The others are those of the canvas, for slides. */
export const slideListKeys = new KeyTable({
  select: [
    { key: "ArrowUp", shift: "any" },
    { key: "ArrowDown", shift: "any" },
  ],
  add: [{ key: "Enter" }],
  previous: [{ key: "ArrowUp", alt: true }],
  next: [{ key: "ArrowDown", alt: true }],
  rename: [{ key: "F2" }],
});

type Items = (MenuItem | null)[];

export interface LayoutItemOptions {
  readonly deck: Deck;
  readonly commands: SlideCommands;
  /** 「レイアウト」, or what the menu calls it. With several slides selected it says how many. */
  readonly label: string;
  /** Opens the pictures of the layouts. */
  openPictures(): void;
  after?(): void;
}

/**
 * Gives the selected slides another layout. The layouts of another master change the look of the slides as well, so they
 * are chosen by their pictures.
 */
export function layoutItem({ deck, commands, label, openPictures, after }: LayoutItemOptions): MenuItem {
  const { masterLayouts: layouts = [] } = deck;
  const ids = commands.selected;
  const current = commands.layout(ids);
  const master = (layouts.find(({ id }) => id === current) ?? layouts[0])?.masterId;
  const name = ids.length > 1 ? `${ids.length}枚の${label}` : label;
  if (!layouts.length) return { id: "layout", label: name, disabled: true, reason: "この文書にはレイアウトがありません" };
  const then = (run: () => void) => () => {
    run();
    after?.();
  };
  return {
    id: "layout",
    label: name,
    children: [
      ...layouts
        .filter(({ masterId }) => masterId === master)
        .map(({ id, name }) => ({
          id: `layout-${id}`,
          label: name,
          checked: id === current,
          run: then(() => commands.setLayout(id, ids)),
        })),
      null,
      { id: "layouts", label: "絵で選ぶ…", run: openPictures },
      {
        id: "layout-reset",
        label: "レイアウトの形に戻す",
        disabled: !canResetSlideLayouts(deck, ids),
        reason: "レイアウトのないスライドがあります",
        run: then(() => commands.resetLayouts(ids)),
      },
    ],
  };
}

interface SlideMenuOptions {
  readonly deck: Deck;
  readonly commands: SlideCommands;
  readonly platform: string;
  /** The slide that the menu is of, or undefined when the document has none. */
  readonly slideId: string | undefined;
  cut(): void;
  copy(): void;
  paste(): void;
  copyImage(): void;
  openLayouts(): void;
  /** Copies slides from another document, after the current one. */
  openSlideImport(): void;
  startSection(slideId: string): void;
  /** Gives the focus back to the list, which draws the slides again. */
  focus(): void;
}

/**
 * The items work on the slides that are selected when the menu opens, whatever others do to the selection while it is
 * open, and say how many there are.
 */
export function slideItems(options: SlideMenuOptions): Items {
  const { deck, commands, platform, slideId } = options;
  const ids = commands.selected;
  const count = ids.length > 1 ? `${ids.length}枚を` : "";
  const none = !ids.length && "先にスライドを選んでください";
  const hidden = allSlidesHidden(deck, ids);
  const item = (id: string, label: string, run: () => void, reason: string | false = none, shortcut?: string): MenuItem => ({
    id,
    label,
    disabled: !!reason,
    ...(reason && { reason }),
    ...(shortcut && { shortcut }),
    run: () => {
      run();
      options.focus();
    },
  });
  const command = (id: "cut" | "copy" | "paste" | "duplicate" | "delete", run: () => void, reason: string | false = none) =>
    item(id, (id === "paste" ? "" : count) + COMMAND_NAMES[id], run, reason, canvasKeys.label(id, platform));
  const move = (to: SlideMove, label: string, end: string) =>
    item(
      `move-${to}`,
      label,
      () => commands.move(to, ids),
      !commands.canMove(to, ids) && end,
      to === "previous" || to === "next" ? slideListKeys.label(to, platform) : undefined,
    );
  const FIRST = "先頭にあります",
    LAST = "末尾にあります";
  return [
    command("cut", options.cut),
    command("copy", options.copy),
    command("paste", options.paste, false),
    null,
    item("add-slide", "スライドを追加", () => commands.add(), false, slideListKeys.label("add", platform)),
    command("duplicate", () => commands.duplicate(ids)),
    command("delete", () => commands.delete(ids)),
    null,
    layoutItem({ deck, commands, label: "レイアウト", openPictures: options.openLayouts, after: options.focus }),
    {
      id: "move",
      label: `${count}並べ替え`,
      disabled: !!none,
      ...(none && { reason: none }),
      children: [move("previous", "前へ", FIRST), move("next", "後へ", LAST), move("first", "先頭へ", FIRST), move("last", "末尾へ", LAST)],
    },
    null,
    item("skip", `${count}発表で${hidden ? "飛ばさない" : "飛ばす"}`, () => commands.setHidden(!hidden, ids)),
    {
      id: "section",
      label: "ここからセクション",
      disabled: !slideId || deck.sections?.some(({ slideIds }) => slideIds[0] === slideId) === true,
      reason: slideId ? "セクションの先頭のスライドです" : "先にスライドを選んでください",
      run: () => slideId && options.startSection(slideId),
    },
    item("copy-image", COMMAND_NAMES["copy-image"], options.copyImage, none || (ids.length > 1 && "1枚だけ選んでください")),
    { label: "別の文書からスライドを追加", run: options.openSlideImport },
  ];
}

interface SectionMenuOptions {
  readonly deck: Deck;
  readonly platform: string;
  readonly sectionId: string;
  rename(): void;
  selectSlides(): void;
  /** Moves the section up or down among the others. */
  move(by: -1 | 1): void;
  /** Folds all sections, or none. */
  foldAll(folded: boolean): void;
  remove(): void;
  removeAll(): void;
  deleteWithSlides(): void;
}

export function sectionItems({ deck, platform, sectionId, ...actions }: SectionMenuOptions): Items {
  const sections = deck.sections ?? [];
  const index = sections.findIndex(({ id }) => id === sectionId);
  const slides = sections[index]?.slideIds.length ?? 0;
  const move = (key: "previous" | "next", label: string, by: -1 | 1, end: boolean, reason: string): MenuItem => ({
    label,
    disabled: end,
    reason,
    shortcut: slideListKeys.label(key, platform),
    run: () => actions.move(by),
  });
  return [
    { label: "セクション名を変更", shortcut: slideListKeys.label("rename", platform), run: actions.rename },
    ...(slides ? [{ label: "中のスライドをすべて選ぶ", run: actions.selectSlides }] : []),
    null,
    move("previous", "セクションを上へ", -1, index === 0, "いちばん上にあります"),
    move("next", "セクションを下へ", 1, index === sections.length - 1, "いちばん下にあります"),
    null,
    { label: "すべて折りたたむ", run: () => actions.foldAll(true) },
    { label: "すべて展開", run: () => actions.foldAll(false) },
    null,
    { label: "セクションを解除（スライドは残す）", run: actions.remove },
    { label: "すべてのセクションを解除", run: actions.removeAll },
    ...(slides ? [{ label: `セクションとスライド${slides}枚を削除`, run: actions.deleteWithSlides }] : []),
  ];
}
