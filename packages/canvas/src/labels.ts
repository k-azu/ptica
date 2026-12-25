// The wording of the handles, of the text that the renderer draws on the canvas, and of the history names of drags and
// text editing. Each text goes through the host's translate when it is shown, as the menu and the status line do. The
// history names are not shown, so like the canvas's own history names they are not translated.
import type { Placeholder } from "@ptica/core/app-api";
import type { ResizeDirection } from "@ptica/core/engine";
import type { CropEdge, DragLabels, HandleLabels, TransformHandle } from "@ptica/interaction";
import type { RenderLabels } from "@ptica/renderer/adapter";
import type { TextEditingLabels } from "@ptica/text-editor";
import type { BandLabels } from "./table-bands.ts";

const POSITIONS: Record<ResizeDirection, string> = {
  nw: "左上",
  n: "上中央",
  ne: "右上",
  w: "左中央",
  e: "右中央",
  sw: "左下",
  s: "下中央",
  se: "右下",
};
const EDGES: Record<CropEdge, string> = { left: "左", right: "右", top: "上", bottom: "下" };

function handleName(handle: TransformHandle, several = false): string {
  if (several) return "direction" in handle ? `選んだものの${POSITIONS[handle.direction]}を拡大縮小` : "選んだものを回転";
  switch (handle.kind) {
    case "shape":
      return `図形の${POSITIONS[handle.direction]}を拡大縮小`;
    case "table":
      return `表の${POSITIONS[handle.direction]}を拡大縮小`;
    case "image":
      return `画像の${POSITIONS[handle.direction]}を拡大縮小`;
    case "group":
      return `グループの${POSITIONS[handle.direction]}を拡大縮小`;
    case "crop":
      return `画像の${EDGES[handle.edge]}を切り抜き`;
    case "line":
      return handle.end === "start" ? "線の始点" : "線の終点";
    case "rotate":
      return "要素を回転";
  }
}

export function handleLabels(translate: (text: string) => string): HandleLabels & BandLabels {
  return {
    tableBand: (axis, index) => translate(`${index + 1}${axis === "row" ? "行" : "列"}目を選ぶ`),
    addToTable: (axis) => translate(axis === "row" ? "ここに行を足す" : "ここに列を足す"),
    handle: (handle, several) => translate(handleName(handle, several)),
    adjustment: (index) => translate(`形を変えるハンドル ${index + 1}`),
    point(kind, number) {
      const [name, title] = {
        point: [`点 ${number}`, "ドラッグで動かす。Delete で消す"],
        control: [`点 ${number} の曲がり具合`, "ドラッグで曲がり具合を変える。Delete でまっすぐにする"],
        segment: [`点 ${number} の次の線`, "ドラッグで曲げる。押すと、そこに点を足す"],
      }[kind] as [string, string];
      return { name: translate(name), title: translate(title) };
    },
    connectorAdjustment: (curved) =>
      translate(
        curved
          ? "ドラッグで曲がり具合を変更。ダブルクリックで自動の通り道に戻す"
          : "ドラッグで辺を移動・向きを変更。Shift+ドラッグかスペースで迂回を追加。ダブルクリックで自動の通り道に戻す",
      ),
    get connectorSegment() {
      return translate("端の辺。ドラッグか矢印で迂回を追加・ダブルクリックで自動の通り道に戻す");
    },
    tableBorder(axis, index) {
      const column = axis === "column";
      const name = `${index + 1}${column ? "列" : "行"}目の${column ? "右" : "下"}境界`;
      return {
        name: translate(name),
        title: translate(`${name}をドラッグして${column ? "列の幅" : "行の高さ"}を変更。ダブルクリックで中身に合わせる`),
      };
    },
    get moveTable() {
      return translate("外枠をドラッグして表を移動");
    },
    get moveTextBox() {
      return translate("テキストボックスを移動");
    },
  };
}

const PLACEHOLDER_PROMPTS: Partial<Record<Placeholder["kind"], string>> = {
  title: "タイトルを入力",
  body: "本文を入力",
  picture: "ダブルクリックして画像を挿入",
  footer: "フッター",
  date: "日付",
};

/** What an empty placeholder shows in place of its text. */
export const placeholderPrompt = (kind: Placeholder["kind"]): string => PLACEHOLDER_PROMPTS[kind] ?? "テキストを入力";

export function renderLabels(translate: (text: string) => string): RenderLabels {
  return {
    unsupportedElement: (extension) => translate(`未対応の要素: ${extension}`),
    placeholder: (kind) => translate(placeholderPrompt(kind)),
    placeholderLevel: (level) => translate(`${level + 1}段目`),
  };
}

export const DRAG_LABELS: DragLabels = {
  move: "移動",
  copy: "複製",
  transform: "寸法・切り抜きの変更",
  adjust: "形の変更",
  detour: "コネクタの迂回を追加",
  bend: "線を曲げる",
  resizeTable: "表の大きさの変更",
};

export const TEXT_EDITING_LABELS: TextEditingLabels = {
  typing: "テキストの編集",
  textFormat: "文字の書式",
  paragraphFormat: "段落の書式",
  listLevel: "箇条書きの段の変更",
};
