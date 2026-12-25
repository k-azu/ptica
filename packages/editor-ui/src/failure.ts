// What a person reads when a part of the editor around the canvas could not do what they asked. The canvas has the table
// for the codes of the core, the renderer and itself.
import type { FailureAdvice } from "@ptica/canvas";
import type { EditorNoticeAction } from "./notices.ts";

/** For the codes of the SDK, the exports, the extensions and the editor itself. See FailureAdvice. */
export const EDITOR_ADVICE: FailureAdvice = {
  "change-not-latest": "そのあとで文書が変わりました。1 つずつ元に戻してください。",
  "fullscreen-refused": "大きく見せるときは、ブラウザーを F11 で全画面にしてください。",
  "invalid-chart-data": "グラフのデータを確かめてから、もう一度試してください。",
  "invalid-slide-count": "マスターとレイアウトは、スライドを 1 枚のままにしてください。",
  "invalid-smartart": "図の項目を確かめてから、もう一度試してください。",
  "no-masters": "マスターのある文書を選んでください。",
  "not-smartart": "図を選び直してから、もう一度試してください。",
  "popup-blocked": "このページのポップアップを許可してから、もう一度開いてください。",
  "slide-size-differs": "スライドの大きさが同じ文書を選んでください。",
  "smartart-node-limit": "この図に入れられる項目の数の範囲を超えます。図の種類を変えてください。",
  "unsupported-smartart-layout": "この項目の数には使えません。項目の数か、図の種類を変えてください。",
  "unsupported-view-state": "この選択や絞り込みは保存できません。操作を変えてから、もう一度試してください。",
  "view-changed": "途中でグラフの表示が変わりました。もう一度試してください。",
  // Causes in the program, a host or an extension
  "duplicate-part": null,
  "duplicate-value": null,
  "element-export-failed": null,
  "extension-conflict": null,
  "extension-export": null,
  "invalid-custom-geometry": null,
  "invalid-date": null,
  "invalid-freeform": null,
  "invalid-geometry": null,
  "invalid-index": null,
  "invalid-number": null,
  "invalid-option": null,
  "missing-option": null,
  "missing-writer": null,
  "unsupported-workbook": null,
};

const BROKEN = "ファイルが途中で切れているか、壊れています。保存し直したものか、Git の前の版を使ってください。";

/** For reading a .ptica file, where the codes of the document and its archive speak of the file. */
export const FILE_ADVICE: FailureAdvice = {
  "invalid-archive": BROKEN,
  "invalid-document": BROKEN,
  "invalid-encoding": BROKEN,
  "invalid-id": BROKEN,
  "invalid-image": BROKEN,
  "invalid-part-path": BROKEN,
  "invalid-template-set": BROKEN,
  "missing-media": BROKEN,
  "missing-part": BROKEN,
  "not-found": BROKEN,
  "unsupported-media": BROKEN,
  "limit-exceeded": "ファイルが大きすぎます。画像を減らした文書を使ってください。",
  "unsupported-format": "Ptica の文書（.ptica）を選んでください。",
  "unsupported-schema-version": "この版の Ptica では開けない文書です。Ptica を更新してから、もう一度試してください。",
};

/** Where the reason of a failure goes, which the person does not read: the code and the English message of its error. */
export interface EditorLog {
  write(what: string, error: unknown): void;
  /** Shows the log to the person. A failure that no advice helps with offers it. */
  open?(): void;
}

export interface FailureOptions {
  /** What the person can do about it at once, such as trying again. */
  actions?: readonly EditorNoticeAction[];
  /** For codes that mean something else here than elsewhere. */
  advice?: FailureAdvice;
}

/** Tells the person that `what` could not be done, such as 「文書を開けませんでした」. See StandardEditor.showFailure. */
export type ShowFailure = (what: string, error: unknown, options?: FailureOptions) => void;
