// The workspace that a trial starts from. The runner passes it to the evaluation page as JSON.
import type { Deck } from "@ptica/extension-office/model";
import type { DocumentTemplate } from "../../apps/vscode/src/document-template.ts";

export type Workspace = {
  /** The path of the document that the request is about. */
  target: string;
  /** The slide documents in the workspace. A closed document must be opened before its content can be read or edited. */
  documents: { path: string; deck: Deck; closed?: boolean }[];
  /** The template of the target document when the request asks the actor to create it. It does not exist until then. */
  create?: DocumentTemplate;
  /** Workspace image files, in base64. */
  images?: { path: string; data: string }[];
};
