import type { Operation, Proposal } from "@ptica/extension-office/model";
import type * as vscode from "vscode";
import type { DocumentAutoSave } from "./auto-save.ts";
import type { ImageTransfer } from "./image-transfer.ts";
import type { ProposalDecisions } from "./proposal-decisions.ts";
import type { DocumentSession } from "./session.ts";
import type { SlideDocument } from "./slide-document.ts";

/** A slide document open in the slide editor, with its session and views. */
export interface OpenDocument {
  autoSave?: DocumentAutoSave;
  restoringHistory?: boolean;
  document: SlideDocument;
  session: DocumentSession;
  images: Record<string, Uint8Array>;
  stagedImages: Record<string, Uint8Array>;
  panels: Set<vscode.WebviewPanel>;
  ready: Map<vscode.WebviewPanel, { promise: Promise<void>; resolve(): void }>;
  transfers: WeakMap<vscode.WebviewPanel, ImageTransfer>;
  requests: Map<number, { resolve: (value: unknown) => void; reject: (error: Error) => void }>;
  /** 処理中の反映・破棄。同じ提案への重なった依頼（ボタンの連続クリックなど）をまとめる。 */
  decisions: ProposalDecisions;
  measure: (proposal: Proposal) => Promise<Operation[]>;
}
/** The documents open in the slide editor, by URI. */
export const documents = new Map<string, OpenDocument>();
export const viewTypeOf = (document: SlideDocument) => (document.extension === ".ptica" ? "ptica.archive" : "ptica.editor");
