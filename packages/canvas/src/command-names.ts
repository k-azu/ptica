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
