// Why the canvas did not do what was asked, when the content or the state does not allow it. Where a person's action
// meets a refusal, the canvas shows its reason on the status line in the words of the editor UI. A host that called a
// method branches on its code, the reason. Its message is English, for that host and for logs.
import { OperationError } from "@ptica/core/app-api";

/** The status line text of each reason, in the Japanese of the editor UI. */
const REASONS = {
  "needs-slide": "この操作にはスライドが必要です",
  "select-elements": "コピーする要素を選んでください",
  "select-slides": "コピーするスライドを選んでください",
  "no-slides-to-paste": "貼り付けるスライドがありません",
  "slide-size-differs": "スライド寸法が異なるため貼り付けできません",
  "no-target-table": "貼り付け先の表がありません",
  "table-too-large": "表の行列は100までです",
  "merged-cells-outside": "貼り付け範囲外まで結合されたセルがあります。結合を解除してください",
  "document-switched": "読み込み中に文書が切り替わりました",
  "not-editable": "編集中の変換や AI の変更の確認を終えてください",
  "placeholder-changed": "挿入先の画像プレースホルダーが変更されました",
  "image-gone": "差し替える画像がありません",
  "slide-deleted": "挿入先のスライドが削除されました",
  "no-slide-to-copy": "コピーするスライドがありません",
  "document-changed": "状態の取得中に文書が更新されました",
} as const;

type RefusalReason = keyof typeof REASONS;

/** A person's action that the content or the state does not allow. */
export class Refusal extends OperationError {
  declare readonly code: RefusalReason;
  constructor(reason: RefusalReason, message: string) {
    super(reason, message);
  }
}

/** The status line text of a reason. */
export function refusalText(reason: RefusalReason): string {
  return REASONS[reason];
}

/** The status line text of a failure: the reason of a refusal, or else the message of the error. */
export function statusText(error: unknown): string {
  if (error instanceof Refusal) return REASONS[error.code];
  return error instanceof Error ? error.message : String(error);
}
