// The menus of the list of masters and layouts, as data: one for a layout, and one for a master.
import { COMMAND_NAMES, canvasKeys, type MenuItem } from "@ptica/canvas";
import type { Deck } from "@ptica/core/app-api";
import { type Design, type DesignCommands, isLayout } from "./design-commands.ts";
import { slideListKeys } from "./slide-menu.ts";

type Items = (MenuItem | null)[];

interface DesignMenuOptions {
  readonly deck: Deck;
  readonly commands: DesignCommands;
  readonly platform: string;
  readonly design: Design;
  rename(): void;
  /** Gives the focus back to the list, which draws its pictures again. */
  focus(): void;
}

export function designItems({ deck, commands, platform, design, rename, focus }: DesignMenuOptions): Items {
  const { id } = design;
  const item = (id: string, label: string, run: () => void, reason?: string, shortcut?: string): MenuItem => ({
    id,
    label,
    disabled: reason !== undefined,
    ...(reason !== undefined && { reason }),
    ...(shortcut && { shortcut }),
    run: () => {
      run();
      focus();
    },
  });
  const named: MenuItem = { id: "rename", label: "名前を変更", shortcut: slideListKeys.label("rename", platform), run: rename };
  const remove = (label: string) =>
    item("delete", label, () => commands.delete(id), commands.reasonToKeep(id), canvasKeys.label("delete", platform));
  if (!isLayout(design)) {
    const count = (deck.masterLayouts ?? []).filter(({ masterId }) => masterId === id).length;
    return [
      item("add-layout", "レイアウトを追加", () => commands.addLayout(id)),
      null,
      named,
      null,
      remove(count ? `マスターとレイアウト${count}個を削除` : "マスターを削除"),
    ];
  }
  const move = (key: "previous" | "next", label: string, by: -1 | 1, end: string) =>
    item(`move-${key}`, label, () => commands.move(id, by), commands.canMove(id, by) ? undefined : end, slideListKeys.label(key, platform));
  const isDefault = deck.defaultMasterLayoutId === id;
  return [
    item("duplicate", COMMAND_NAMES.duplicate, () => commands.duplicate(id), undefined, canvasKeys.label("duplicate", platform)),
    {
      id: "move",
      label: "並べ替え",
      children: [move("previous", "上へ", -1, "マスターのいちばん上にあります"), move("next", "下へ", 1, "マスターのいちばん下にあります")],
    },
    named,
    item("default", "既定にする", () => commands.makeDefault(id), isDefault ? "既定のレイアウトです" : undefined),
    remove(COMMAND_NAMES.delete),
    null,
    item("add-layout", "レイアウトを追加", () => commands.addLayout(design.masterId)),
  ];
}
