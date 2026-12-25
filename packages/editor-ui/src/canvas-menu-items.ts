// What the editor adds to the menu of the canvas: what its panels, its dialogs and its bubble offer for the same thing.
import { COMMAND_NAMES, type MenuItem, type SlideCanvas } from "@ptica/canvas";
import { isSlide, locateElement } from "@ptica/core/app-api";
import { BULLET_KINDS, changeBulletLevel, LEVEL_NAMES, newBullet } from "./bullet-properties.ts";
import type { ApplyEdit } from "./property-edit.ts";
import type { SlideCommands } from "./slide-commands.ts";
import { layoutItem } from "./slide-menu.ts";

/** What the items use of the editor. */
interface MenuActions {
  readonly canvas: SlideCanvas;
  readonly commands: SlideCommands;
  readonly edit: ApplyEdit;
  /** The key of a command of edited text, as the keyboard of the person names it. */
  keyOf(command: "link" | "levelUp" | "levelDown"): string;
  openLink(): void;
  openShapes(): void;
  openTables(): void;
  /** Opens the layouts with their pictures, where the slide can take another one. */
  openLayouts(): void;
  /** Edits a layout or a master in the place of the slide, with one of its placeholders selected. */
  editDesign(id: string, placeholderId: string): void;
  /** Shows the settings of what is selected. */
  openFormat(): void;
  openDescription(): void;
  openSlideSettings(section?: "background" | "page-numbering"): void;
}

type Items = (MenuItem | null)[];

/** The items of the canvas with those of the editor next to the related ones. */
export function withEditorItems(items: Items, actions: MenuActions): Items {
  const { selection, mode, design } = actions.canvas.state;
  if (mode.kind === "text") {
    const opens = items.filter((item) => item?.id === "open-link");
    const others = items.filter((item) => item?.id !== "open-link");
    return insertBefore(others, "select-all", [...textItems(actions, opens), null]);
  }
  if (!selection.length) {
    const sized = design
      ? items.filter((item) => item?.id !== "insert-table")
      : items.map((item) => (item?.id === "insert-table" ? { ...item, run: () => actions.openTables() } : item));
    return [
      ...insertBefore(sized, "insert-image", [{ id: "insert-shape", label: "図形を挿入", run: () => actions.openShapes() }]),
      null,
      ...slideItems(actions),
    ];
  }
  const numbered: Items = design
    ? []
    : [{ id: "page-number-settings", label: "ページ番号の設定", run: () => actions.openSlideSettings("page-numbering") }];
  return [
    ...insertBefore(items, "page-number-to-text", numbered),
    ...layoutItems(actions),
    ...(selection.length === 1 && !actions.canvas.state.cells
      ? [{ id: "description", label: "代替テキスト…", run: () => actions.openDescription() }]
      : []),
    { id: "format", label: "書式を設定", run: () => actions.openFormat() },
  ];
}

/** A placeholder of a slide leads to the one of the layout that gives it its place and format. */
function layoutItems({ canvas, editDesign }: MenuActions): Items {
  const { deck } = canvas.editor;
  const { selection } = canvas.state;
  const { surface, element } = (selection.length === 1 && locateElement(deck, selection[0]!)) || {};
  const sourceId = element?.placeholder?.sourceId;
  const source = surface && isSlide(surface) && sourceId ? locateElement(deck, sourceId)?.surface : undefined;
  return source ? [{ id: "edit-layout", label: "レイアウトを編集", run: () => editDesign(source.id, sourceId!) }] : [];
}

function insertBefore(items: Items, id: string, added: Items): Items {
  const index = items.findIndex((item) => item?.id === id);
  return index < 0 ? items : items.toSpliced(index, 0, ...added);
}

/** `opens` is the item that opens the link at the caret, where there is one. */
function textItems({ canvas, edit, keyOf, openLink }: MenuActions, opens: Items): Items {
  const format = canvas.text.currentFormat();
  const kind = format && !format.mixed.has("bullet") ? format.paragraph.bullet.kind : undefined;
  return [
    { id: "link", label: `${COMMAND_NAMES.link}…`, shortcut: keyOf("link"), run: openLink },
    ...opens,
    {
      id: "bullets",
      label: "箇条書き",
      children: [
        ...Object.entries(BULLET_KINDS).map(([value, { label }]) => ({
          id: `bullets-${value}`,
          label,
          checked: value === kind,
          run: () => canvas.text.format({}, { bullet: newBullet(value as keyof typeof BULLET_KINDS) }),
        })),
        null,
        { id: "outdent", label: LEVEL_NAMES.up, shortcut: keyOf("levelUp"), run: () => changeBulletLevel(canvas, edit, -1) },
        { id: "indent", label: LEVEL_NAMES.down, shortcut: keyOf("levelDown"), run: () => changeBulletLevel(canvas, edit, 1) },
      ],
    },
  ];
}

function slideItems({ canvas, commands, openLayouts, openSlideSettings }: MenuActions): Items {
  const { deck } = canvas.editor;
  const background = { id: "background", label: "背景を変える", run: () => openSlideSettings("background") };
  if (canvas.state.design) return [background];
  const slide = deck.slides[canvas.state.slideIndex];
  return [
    ...(slide && deck.masterLayouts?.length ? [layoutItem({ deck, commands, label: "レイアウトを変更", openPictures: openLayouts })] : []),
    ...(slide ? [background] : []),
    { id: "slide-settings", label: "スライドの設定", run: () => openSlideSettings() },
  ];
}
