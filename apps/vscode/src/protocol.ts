import type { Deck, Operation } from "@ptica/extension-office/model";
export interface DocumentPatch {
  baseVersion: number;
  version: number;
  operations: readonly Operation[];
  images: Record<string, number[]>;
}
export interface Snapshot {
  extensions?: { id: string; version: number }[];
  title?: string;
  dirty?: boolean;
  restoring?: boolean;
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
}
