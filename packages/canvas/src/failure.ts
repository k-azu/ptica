// What a person reads when the canvas could not do what they asked. An error names its cause with a code and an English
// message, for a host and for logs. The person reads what could not be done and what to do next.
import { type Deck, type Diagnostic, OperationError } from "@ptica/core/app-api";
import { inBoundGroup } from "@ptica/core/engine";
import type { CanvasMessage } from "./canvas-api.ts";

/**
 * What to do next, by the code of the error, in the Japanese of the editor UI. null is for a cause that the person
 * cannot act on, so that only another try is left. A code from the core, the renderer or the canvas needs a line here.
 */
export type FailureAdvice = Readonly<Record<string, string | null>>;

export const REFUSALS = {
  "needs-slide": "スライドを追加してから、もう一度試してください。",
  "select-elements": "要素を選んでから、もう一度試してください。",
  "select-slides": "スライドを選んでから、もう一度試してください。",
  "no-slides-to-paste": "スライドをコピーしてから、もう一度試してください。",
  "nothing-to-paste": "文字、表、画像のどれかをコピーしてから、もう一度試してください。",
  "no-table": "表計算で範囲をコピーしてから、もう一度試してください。",
  "clipboard-blocked": "Ctrl+V（Mac は ⌘+V）を押して貼り付けてください。",
  "no-target-table": "貼り付ける表を選び直してください。",
  "table-too-large": "表は 100 行 100 列までです。コピーする範囲を小さくしてください。",
  "merged-cells-outside": "貼り付ける範囲の外まで結合したセルがあります。結合を解除してから、もう一度試してください。",
  "document-switched": "途中で別の文書に替わりました。もう一度試してください。",
  "not-editable": "文字の変換や AI の変更の確認を終えてから、もう一度試してください。",
  "placeholder-changed": "途中で入力枠が変わりました。もう一度試してください。",
  "image-gone": "途中で元の画像がなくなりました。画像を挿入し直してください。",
  "slide-deleted": "途中でスライドが削除されました。ほかのスライドで、もう一度試してください。",
  "no-slide-to-copy": "スライドを追加してから、もう一度試してください。",
  "document-changed": "途中で文書が変わりました。もう一度試してください。",
  "no-point": "消す点を選んでから、もう一度試してください。",
  "points-needed": "線には 2 つ、閉じた形には 3 つの点が要ります。",
  "bound-group": "図の項目は、1 つだけ足したり消したりできません。図の全体を選んでください。",
  "unsupported-link": "開けるのは、http、https、mailto のリンクだけです。リンク先を直してください。",
  "linked-slide-deleted": "リンク先のスライドは削除されました。リンク先を直してください。",
} as const;

const CANVAS_ADVICE: FailureAdvice = {
  ...REFUSALS,
  // Images and the clipboard
  "unsupported-media": "PNG、JPEG、GIF、SVG のどれかを選んでください。",
  "invalid-image": "ファイルが壊れているかもしれません。別の画像を選んでください。",
  "missing-media": "文書の中に画像のデータがありません。画像を差し替えてから、もう一度試してください。",
  "unsupported-environment": "このブラウザーでは使えません。別のブラウザーで試してください。",
  "unsupported-format": "コピーし直してから、もう一度試してください。",
  // Other edits that came first
  "base-too-old": "ほかの変更と重なりました。もう一度試してください。",
  "concurrent-edit": "ほかの変更と重なりました。もう一度試してください。",
  "invalid-history": "ほかの変更と重なるため、履歴では戻せません。手で直してください。",
  "not-found": "対象がなくなりました。選び直してから、もう一度試してください。",
  "target-deleted": "対象がなくなりました。選び直してから、もう一度試してください。",
  busy: "文字の変換を終えてから、もう一度試してください。",
  // What the document allows
  cycle: "グループを、そのグループの中へは移せません。別の場所を選んでください。",
  "date-field-text": "自動で変わる日付です。文書の設定のフッターで、固定の日付に変えてください。",
  "default-layout": "追加時の既定のレイアウトです。別のレイアウトを既定にしてから、もう一度試してください。",
  "invalid-connection": "つなぐ図形を選び直してください。",
  "invalid-header-footer": "フッターと日付は、改行を入れずに入力してください。",
  "invalid-range": "表は 100 行 100 列までです。結合したセルがあるときは、結合したセル全体を選んでください。",
  "invalid-replacement": "置き換える文字は、改行を入れずに入力してください。",
  "invalid-table": "行と列は、それぞれ 1 から 100 までにしてください。",
  "invalid-table-transform": "表やグラフは回転と反転ができません。グループの回転と反転を戻してから、もう一度試してください。",
  "invalid-target": "選んでいる要素には使えません。別の要素を選んでください。",
  "invalid-tsv": "表の引用符が閉じていません。コピーし直してください。",
  "master-in-use": "使っているスライドがあります。スライドのレイアウトを変えてから、もう一度試してください。",
  "page-number-start": "0 から 9999 までの整数を入力してください。",
  "page-number-text": "ページ番号の文字は変えられません。文書の設定の開始番号を変えてください。",
  "text-overflow": "文字が枠に入りません。枠を広げるか、文字を減らしてください。",
  "unknown-extension": "この文書を作ったアプリで編集してください。",
  "missing-renderer": "未対応の要素があります。要素を削除してから、もう一度試してください。",
  "limit-exceeded": "文書が大きすぎます。スライドや画像を減らしてから、もう一度試してください。",
  "invalid-crop": "左右と上下の切り抜きは、それぞれ合わせて 100% より小さくしてください。",
  // Causes in the program, a host or an extension
  "cyclic-reference": null,
  "derived-operation": null,
  "duplicate-id": null,
  "extension-capabilities": null,
  "extension-command": null,
  "extension-create": null,
  "extension-data": null,
  "extension-definition": null,
  "extension-hook": null,
  "extension-input": null,
  "extension-migration": null,
  "extension-operation": null,
  "external-element-reference": null,
  "hook-reentry": null,
  "invalid-adjustment": null,
  "invalid-angle": null,
  "invalid-attachment": null,
  "invalid-batch": null,
  "invalid-batch-size": null,
  "invalid-cell-ids": null,
  "invalid-connector-path": null,
  "invalid-custom-export": null,
  "invalid-document": null,
  "invalid-drag": null,
  "invalid-geometry-vertex": null,
  "invalid-grid-spacing": null,
  "invalid-id": null,
  "invalid-inset": null,
  "invalid-layout": null,
  "invalid-measurement": null,
  "invalid-metadata": null,
  "invalid-offset": null,
  "invalid-operation": null,
  "invalid-plugin": null,
  "invalid-point": null,
  "invalid-prop": null,
  "invalid-property-extension": null,
  "invalid-resize": null,
  "invalid-size": null,
  "invalid-snap": null,
  "invalid-source": null,
  "invalid-style": null,
  "invalid-template-set": null,
  "invalid-zoom": null,
  "master-placeholder": null,
  "measurement-required": null,
  "render-failed": null,
  "template-set": null,
  "transaction-check": null,
  "unknown-command": null,
  "unsupported-custom-export": null,
  "unsupported-schema-version": null,
  "unsupported-view-state": null,
  "view-changed": null,
  "view-disposed": null,
};

const TRY_AGAIN = "もう一度試してください。";

/** A person's action that the content or the state does not allow. */
export class Refusal extends OperationError {
  declare readonly code: keyof typeof REFUSALS;
  // oxlint-disable-next-line no-useless-constructor -- it narrows the reasons that a caller can give.
  constructor(reason: keyof typeof REFUSALS, message: string) {
    super(reason, message);
  }
}

/** Refuses to add children to a group, or to take some out, when an extension decides which ones it has. */
export function requireFreeChildren(deck: Deck, ids: readonly string[]): void {
  if (inBoundGroup(deck, ids)) throw new Refusal("bound-group", "An extension decides which children this group has.");
}

/** The error of a transaction that the document refused. */
export function transactionError(errors: readonly Pick<Diagnostic, "code" | "message">[]): OperationError {
  return new OperationError(errors[0]!.code, errors.map(({ message }) => message).join(" / "));
}

/** What the person can do about an error, or undefined when no table knows its code. The first table that does decides. */
export function failureAdvice(error: unknown, ...tables: readonly FailureAdvice[]): string | null | undefined {
  const code = error instanceof Error && "code" in error ? String(error.code) : "";
  return [...tables, CANVAS_ADVICE].find((table) => Object.hasOwn(table, code))?.[code];
}

/** What the person reads: `what` could not be done, such as 「画像を読み込めませんでした」, and then what to do next. */
export function failureText(what: string, error: unknown, ...tables: readonly FailureAdvice[]): string {
  return `${what}。${failureAdvice(error, ...tables) ?? TRY_AGAIN}`;
}

/** What could not be done, by the name of an edit in the history. */
export const editFailed = (label: string) => `「${label}」ができませんでした`;

export function failureMessage(what: string, error: unknown, action?: CanvasMessage["action"]): CanvasMessage {
  return { kind: "error", text: failureText(what, error), failure: { what, error }, ...(action && { action }) };
}
