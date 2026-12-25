import type { ConnectorKind } from "@ptica/core/engine";

/** What the menu calls the commands that the editor around the canvas offers as well, by the id of their item. */
export const COMMAND_NAMES = {
  "order-front": "最前面へ",
  "order-forward": "前へ",
  "order-backward": "後ろへ",
  "order-back": "最背面へ",
  "align-left": "左にそろえる",
  "align-center": "左右の中央",
  "align-right": "右にそろえる",
  "align-top": "上にそろえる",
  "align-middle": "上下の中央",
  "align-bottom": "下にそろえる",
  "distribute-horizontal": "左右に等しく",
  "distribute-vertical": "上下に等しく",
  "replace-image": "画像を差し替え",
  "contain-image": "画像全体を表示",
  "cover-image": "枠いっぱいに表示",
  "fit-rows": "高さを中身に合わせる",
} as const;

/** What a person calls the kinds of lines, wherever they choose one. */
export const CONNECTOR_NAMES = { straight: "直線", elbow: "折れ線", curved: "曲線" } as const satisfies Record<ConnectorKind, string>;

const TABLE_AXIS_COMMANDS = {
  "row-before": "行を上に追加",
  "row-after": "行を下に追加",
  "delete-row": "行を削除",
  "column-before": "列を左に追加",
  "column-after": "列を右に追加",
  "delete-column": "列を削除",
} as const;
export type TableAxisCommand = keyof typeof TABLE_AXIS_COMMANDS;

/** A command for rows or columns by the id of its item, with how many it changes, such as 「3行を削除」. */
export const tableCommandName = (id: TableAxisCommand, count: number): string => `${count > 1 ? count : ""}${TABLE_AXIS_COMMANDS[id]}`;
