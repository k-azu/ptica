// The errors of the tools. Inside the tools, and from them to a host, an error is a DeckToolError. It becomes JSON of the
// form {error, ..., code} only where a result leaves for a language model, so that the agent can choose its next step by
// code.
import { OperationError } from "@ptica/core/app-api";

/**
 * Every code that the tools of llm-tools name, with what it tells the agent that receives it. edit_deck also
 * passes on the code of an operation that core or an extension refuses, with the index of the edit.
 */
export const DECK_TOOL_ERRORS = {
  "invalid-input": "The arguments do not match the tool's schema or each other. Correct them as the diagnostics show.",
  "not-found": "A slide, element, cell, image or design does not exist. Use IDs from read_deck.",
  "unknown-tool": "The host has no tool by this name. Call one of the listed tools.",
  "unknown-edit": "No edit, extension or command has this name. Call get_edit_schema with no arguments to list the edits.",
  "base-unavailable":
    "The version is no longer kept, or is from before the document was opened again. Read the deck again and use its version.",
  "edit-conflict":
    "The same content changed after you read it, by the user or by an earlier edit of yours, so nothing was applied. Make the calls that read lists, keep what the user changed, and retry.",
  "invalid-document": "The edits would make an invalid document. Correct them as the diagnostics show.",
  "asset-not-imported":
    "Edits cannot register an image directly. Place a registered image by assetId, or import one by path where the host supports it.",
  "extension-command-failed": "The extension command refused its arguments. Correct them as the message says.",
  "no-changes": "The extension command made no changes with these arguments.",
  "change-unknown": "This document has no change with this ID. Use an ID that read_deck lists.",
  "editor-busy": "The user is composing text, dragging or typing in the editor. Wait a moment and retry.",
  "measurement-required": "The edit needs text measurement, which the host lacks. Give the height in points.",
  "layout-required": "The slide has no stored layout. Create one with composeSlide first.",
  "invalid-layout": "The layout cannot be built or changed as given. Correct it as the message says.",
  "invalid-edit": "The values of the edit do not work together. Correct them as the message says.",
  "invalid-target": "The edit names the wrong kind of target. Use the target the message names.",
  "invalid-table": "The table values or sizes do not match the table. Correct them as the message says.",
  "invalid-range": "The values do not fit the range of the table. Correct them as the message says.",
  "invalid-size": "A size is missing, too small or does not fit. Correct it as the message says.",
  "invalid-region": "The region extends beyond the original image. Use pixels within the image.",
  "invalid-crop": "The crop extends beyond the original image. Use pixels within the image.",
  "text-line-overlap": "Text lines overlap at the fixed lineSpacing. Omit lineSpacing, or give points that suit the font size.",
  "duplicate-id": "An element with this ID exists. Choose an unused ID.",
  "placeholder-missing": "The layout has fewer placeholders of this kind than requested. Use the kinds the message lists.",
} satisfies Record<string, string>;
export type DeckToolErrorCode = keyof typeof DECK_TOOL_ERRORS;

/** An edit that cannot be expanded, which edit_deck reports with its code and the index of the edit. */
export const editError = (code: DeckToolErrorCode, message: string) => new OperationError(code, message);

export type ToolErrorBody = { error: string; code: string } & Record<string, unknown>;

/** A call that a tool refused, with the body that tells the agent why. */
export class DeckToolError extends Error {
  readonly body: ToolErrorBody;
  constructor(body: ToolErrorBody) {
    super(body.error);
    this.name = "DeckToolError";
    this.body = body;
  }
}

// Every error names a code, which agents and hosts branch on. See "An error includes" in skills/ptica/SKILL.md.
export function fail(code: DeckToolErrorCode, message: string, details: Record<string, unknown> = {}): DeckToolError {
  return new DeckToolError({ error: message, ...details, code });
}
