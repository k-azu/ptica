// What the editor adds to the menu of the canvas: what its panels, its dialogs and its bubble offer for the same thing.
import { COMMAND_NAMES, type MenuItem, type SlideCanvas } from "@ptica/canvas";
import { applyMasterLayout } from "@ptica/core/engine";
import { BULLET_KINDS, changeBulletLevel, LEVEL_NAMES, newBullet } from "./bullet-properties.ts";
import type { ApplyEdit } from "./property-edit.ts";

/** What the items use of the editor. */
interface MenuActions {
  readonly canvas: SlideCanvas;
  readonly edit: ApplyEdit;
  /** The key of a command of edited text, as the keyboard of the person names it. */
  keyOf(command: "link" | "levelUp" | "levelDown"): string;
  openLink(): void;
  openShapes(): void;
  openTables(): void;
  /** Opens the layouts with their pictures, where the slide can take another one. */
  readonly openLayouts?: (() => void) | undefined;
  /** Shows the settings of what is selected. */
  openFormat(): void;
  openDescription(): void;
  openSlideSettings(section?: "background" | "page-numbering"): void;
}

type Items = (MenuItem | null)[];

/** The items of the canvas with those of the editor next to the related ones. */
export function withEditorItems(items: Items, actions: MenuActions): Items {
  const { selection, mode } = actions.canvas.state;
  if (mode.kind === "text") return insertBefore(items, "select-all", [...textItems(actions), null]);
  if (!selection.length) {
    const sized = items.map((item) => (item?.id === "insert-table" ? { ...item, run: () => actions.openTables() } : item));
    return [
      ...insertBefore(sized, "insert-image", [{ id: "insert-shape", label: "図形を挿入", run: () => actions.openShapes() }]),
      null,
      ...slideItems(actions),
    ];
  }
  const numbered: Items = [
    { id: "page-number-settings", label: "ページ番号の設定", run: () => actions.openSlideSettings("page-numbering") },
  ];
  return [
    ...insertBefore(items, "page-number-to-text", numbered),
    ...(selection.length === 1 && !actions.canvas.state.cells
      ? [{ id: "description", label: "代替テキスト…", run: () => actions.openDescription() }]
      : []),
    { id: "format", label: "書式を設定", run: () => actions.openFormat() },
  ];
}

function insertBefore(items: Items, id: string, added: Items): Items {
  const index = items.findIndex((item) => item?.id === id);
  return index < 0 ? items : items.toSpliced(index, 0, ...added);
}

function textItems({ canvas, edit, keyOf, openLink }: MenuActions): Items {
  const format = canvas.text.currentFormat();
  const kind = format && !format.mixed.has("bullet") ? format.paragraph.bullet.kind : undefined;
  return [
    { id: "link", label: `${COMMAND_NAMES.link}…`, shortcut: keyOf("link"), run: openLink },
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

function slideItems({ canvas, edit, openLayouts, openSlideSettings }: MenuActions): Items {
  const { deck } = canvas.editor;
  const slide = deck.slides[canvas.state.slideIndex];
  const layouts = deck.masterLayouts ?? [];
  const current = layouts.find(({ id }) => id === slide?.masterLayoutId);
  // The layouts of another master change the look of the slide as well, so they are chosen by their pictures.
  const near = layouts.filter(({ masterId }) => masterId === (current ?? layouts[0])?.masterId);
  const label = "レイアウトを変更";
  return [
    ...(slide && openLayouts && layouts.length
      ? [
          {
            id: "layout",
            label,
            children: [
              ...near.map(({ id, name }) => ({
                id: `layout-${id}`,
                label: name,
                checked: id === current?.id,
                run: () => edit((deck) => applyMasterLayout(deck, slide.id, id), label),
              })),
              null,
              { id: "layouts", label: "絵で選ぶ…", run: openLayouts },
            ],
          },
        ]
      : []),
    ...(slide ? [{ id: "background", label: "背景を変える", run: () => openSlideSettings("background") }] : []),
    { id: "slide-settings", label: "スライドの設定", run: () => openSlideSettings() },
  ];
}
