// Every code that an agent receives from the MCP tools, with what it tells the agent. It is apart from tool-error.ts,
// which the stdio MCP server bundles, because it includes the codes of llm-tools.
import { DECK_TOOL_ERRORS } from "@ptica/llm-tools";
import { INTERNAL_ERROR } from "./tool-error.ts";

/** The codes that the MCP layer and the hosts that use it add to those of llm-tools, with what each tells the agent. */
const HOST_TOOL_ERRORS = {
  [INTERNAL_ERROR]: "The host could not complete the call. Report it rather than repeating the same call.",
  "stale-version": "The document, or the accepted proposal, is at another version than requested. Inspect or render the returned version.",
  "too-many-slides": "More slides than one call handles. Split the request with slideIds.",
  "proposal-other-document": "The proposal belongs to another document. Use the returned document.",
  "document-busy": "Another change to the document is being applied. Retry after it finishes.",
  "stale-write": "The document changed before the change could be written. Review it again.",
  "invalid-proposal": "The proposal no longer applies to the document.",
  "write-failed": "The host could not write the document.",
  "resync-required": "The host wrote the document, but the editor could not take it in. The host reloads the document.",
  "invalid-image": "The image cannot be used. Check the workspace path and the file type.",
  "image-unavailable": "The data of a registered image is missing.",
  "image-changed": "The image file changed while the host read it. Retry.",
  "document-not-open": "The document is not open. Open it by its listed URI with open_document.",
  "document-open-failed": "The host could not open the document.",
  "document-exists": "A document exists at this path. Use another path, or open the document.",
  "editor-not-open": "The document has no open editor to measure text. Open it by its listed URI with open_document.",
  "editor-closed": "The editor closed during the call. Open the document again and retry.",
  "editor-timeout": "The editor did not respond. Wait briefly and retry.",
  "editor-composing": "The user is composing text with an input method. Retry after the composition ends.",
  "not-connected": "The MCP server cannot reach the host. Open the project in the host and connect the AI integration again.",
  "bridge-timeout": "The host did not respond in time. Retry after it becomes available.",
  unauthorized: "The host refused the connection. Set up the AI integration again.",
} satisfies Record<string, string>;

/** Every code that an agent receives from the MCP tools, with what it tells the agent. */
export const TOOL_ERRORS = { ...DECK_TOOL_ERRORS, ...HOST_TOOL_ERRORS };
export type ToolErrorCode = keyof typeof TOOL_ERRORS;
