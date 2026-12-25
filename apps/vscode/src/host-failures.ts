// What a person reads in the editor when the extension host could not do something. The host names the operation and the
// code. VS Code's own messages, for what has no editor to tell of it, have the same in failures.ts.
import type { FailureAdvice } from "@ptica/canvas";
import { FILE_ADVICE } from "@ptica/editor-ui";
import type { FailedOperation } from "./protocol.ts";

interface HostFailure {
  what: string;
  /** What to do next, where the operation decides it and not the code. */
  next?: string;
  /** For codes that mean something else here than elsewhere. */
  advice?: FailureAdvice;
  /** The request that tries again. */
  again?: "save" | "exportPptx" | "exportOther";
}

export const HOST_FAILURES: Record<FailedOperation, HostFailure> = {
  save: { what: "文書を保存できませんでした", again: "save" },
  "save-as": { what: "別の名前で保存できませんでした" },
  "save-before-rename": {
    what: "名前を変える前に、文書を保存できませんでした",
    next: "編集は残っています。もう一度保存してください。",
    again: "save",
  },
  revert: { what: "保存した内容に戻せませんでした", advice: FILE_ADVICE },
  "read-file": { what: "ファイルの変更を読み込めませんでした", advice: FILE_ADVICE },
  "restore-edits": {
    what: "前回の未保存の編集を読み込めませんでした",
    next: "ファイルの内容を開いています。足りない編集を確かめてください。",
  },
  "export-pptx": { what: "PPTX を書き出せませんでした", again: "exportPptx" },
  export: { what: "書き出せませんでした", again: "exportOther" },
  open: { what: "文書を開けませんでした" },
  create: { what: "文書を作れませんでした" },
  "create-project": { what: "スライドのプロジェクトを作れませんでした" },
  "import-pptx": { what: "PPTX を取り込めませんでした" },
  "set-up-ai": { what: "AI 連携を設定できませんでした" },
  "connect-ai": { what: "AI と接続できませんでした", next: "編集は続けられます。文書を開き直すと、もう一度接続します。" },
  message: { what: "編集画面の操作を受け取れませんでした", next: "文書を開き直してください。" },
};

/** For the codes of the extension host and of the file system of VS Code. */
export const HOST_ADVICE: FailureAdvice = {
  "document-exists": "同じ名前のファイルがあります。別の名前にしてください。",
  "document-is-open": "その文書は開いています。閉じるか、別の名前で取り込んでください。",
  "editor-busy": "文字の変換やドラッグを終えてから、もう一度試してください。",
  "fullscreen-refused": "大きく見せるときは、VS Code の「表示」にある全画面表示か Zen Mode を使ってください。",
  "invalid-input": "プロジェクトの中で、.ptica で終わる名前にしてください。",
  "invalid-mcp-config": ".mcp.json の JSON の書き方を直してから、もう一度試してください。",
  "no-active-document": "書き出す文書を開いてから、もう一度試してください。",
  "no-project": "プロジェクトのフォルダーを開いてから、もう一度試してください。",
  "not-powerpoint": "ファイルが壊れているか、PowerPoint の文書ではありません。PowerPoint で保存し直してください。",
  "popup-blocked": "VS Code の中からは開けません。タブの右クリックで新しいウィンドウにコピーし、そこで「発表」を始めてください。",
  EACCES: "ファイルの権限を確かめてから、もう一度試してください。",
  EBUSY: "ファイルを閉じてから、もう一度試してください。",
  ENOSPC: "ディスクの空きを増やしてから、もう一度試してください。",
  EROFS: "書き込めない場所です。別の場所を選んでください。",
  FileNotFound: "ファイルが見つかりません。場所を確かめてから、もう一度試してください。",
  NoPermissions: "ファイルの権限を確かめてから、もう一度試してください。",
  Unavailable: "ファイルのある場所につながりません。接続を確かめてから、もう一度試してください。",
};
