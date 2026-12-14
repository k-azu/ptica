import type { Deck, Operation } from "@ptica/extension-office/model";
export interface DocumentPatch {
  baseVersion: number;
  version: number;
  operations: readonly Operation[];
  images: Record<string, number[]>;
}
export interface Snapshot {
  accepting?: string | null;
  extensions?: { id: string; version: number }[];
  title?: string;
  dirty?: boolean;
  deck: Deck;
  /** 新規・変更された画像だけ。受信側は文書セッション内で保持する。 */
  images: Record<string, number[]>;
  version: number;
  /** 未承認の提案。画面を開き直しても確認・反映・破棄できるようにする。 */
  proposals?: { id: string; label: string }[];
}
export interface Request {
  extensions?: { id: string; version: number }[];
  kind: "request";
  id: number;
  method: string;
  args?: unknown;
}
export interface Reply {
  kind: "reply";
  id: number;
  value?: unknown;
  error?: string;
  /** A code that the caller can act on, which the extension passes on as a tool error. */
  code?: string;
}

/** An error from the editor view that the extension passes on to tools with its code. */
export function viewError(code: string, message: string): Error & { code: string } {
  return Object.assign(new Error(message), { code });
}

/** The error part of a reply: the message without the error type, such as "Error:", and the code if the error has one. */
export function replyError(error: unknown): Pick<Reply, "error" | "code"> {
  if (!(error instanceof Error)) return { error: String(error) };
  const { code } = error as Error & { code?: unknown };
  return { error: error.message, ...(typeof code === "string" ? { code } : {}) };
}
