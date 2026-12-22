// The errors of the tools. Inside the tools, and from them to a host, an error is a DeckToolError. It becomes JSON of the
// form {error, ..., code} only where a result leaves for a language model, so that the agent can choose its next step by
// code.
import { OperationError } from "@ptica/core/app-api";

/**
 * Every code that the tools of llm-tools name, with what it tells the agent that receives it. propose_edits also
 * passes on the code of an operation that core or an extension refuses, with the index of the edit.
 */
export const DECK_TOOL_ERRORS = {
  "invalid-input": "The arguments do not match the tool's schema or each other. Correct them as the diagnostics show.",
  "not-found": "A slide, element, cell, image or design does not exist. Use IDs from read_deck.",
  "unknown-tool": "The host has no tool by this name. Call one of the listed tools.",
  "unknown-edit": "No edit, extension or command has this name. Call get_edit_schema with no arguments to list the edits.",
  "base-unavailable": "The version is no longer kept. Read the deck again and propose against the current version.",
  "stale-base": "The document changed since this version. Read the deck again and use its current version.",
  "edit-conflict": "The same content changed after the read. Read the deck again and submit a new proposal.",
  "invalid-document": "The edits would make an invalid document. Correct them as the diagnostics show.",
  "asset-not-imported":
    "Edits cannot register an image directly. Place a registered image by assetId, or import one by path where the host supports it.",
  "extension-command-failed": "The extension command refused its arguments. Correct them as the message says.",
  "no-changes": "The extension command made no changes with these arguments.",
  "proposal-pending": "The proposal is still waiting for the user.",
  "proposal-needs-rebuild":
    "The proposal no longer applies to the current document. Its cause says why, and the message says what to do for that cause.",
  "proposal-accepted": "The user accepted the proposal. Read the deck again and start a new proposal from the current version.",
  "proposal-partially-accepted":
    "The user accepted part of the proposal. Read the deck again and propose the rest from the current version.",
  "proposal-rejected": "The user discarded the proposal. Read the deck again and create a new proposal.",
  "proposal-base-rejected": "The proposal closed with the proposal it continued, which the user discarded.",
  "proposal-base-withdrawn": "The proposal closed with the proposal it continued, which the agent withdrew. The user decided nothing.",
  "proposal-continued":
    "Another pending proposal already builds on this one. Build on the last proposal of that chain with after, so that the chain stays one line.",
  "proposal-withdrawn": "The proposal was withdrawn. Create a new proposal on the current version.",
  "invalid-selection": "The parts of the proposal chosen for acceptance cannot be applied as chosen.",
  "proposal-replaced": "A revision replaced the proposal. Use the ID in replacedBy.",
  "proposal-unknown": "No proposal has this ID. Check the ID.",
  "proposal-busy": "The user is applying the proposal. Read the deck with its proposalId to see the outcome.",
  "accept-through-host": "The host writes the document before the editor changes, so it accepts proposals itself.",
  "proposal-mismatch": "The prepared proposal does not belong to the accept in progress.",
  "stale-proposal": "The document changed while the proposal was being accepted.",
  "stale-measurement": "The document changed while the host measured text. Read it again and resubmit.",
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

/** An edit that cannot be expanded, which propose_edits reports with its code and the index of the edit. */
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
