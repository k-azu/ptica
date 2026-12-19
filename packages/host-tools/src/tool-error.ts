// The errors that the MCP tools return to the AI. A host throws them for its own failures too. Their body has the form
// {error, code, ...} of the errors of llm-tools, and no layer between the host and the AI wraps it in a string again, so
// that the AI can choose its next step by code. The stdio MCP server bundles this module, so it imports only types.
import type { ToolErrorBody } from "@ptica/llm-tools";
import type { ToolErrorCode } from "./error-codes.ts";

export type { ToolErrorBody };

/** The code of an error that no layer classified, such as an exception in the host. */
export const INTERNAL_ERROR = "internal-error";

export class ToolError extends Error {
  readonly body: ToolErrorBody;
  /** message is the text to show. It defaults to the error of the body. A body without a code gets internal-error. */
  constructor(body: { error: string; code?: string } & Record<string, unknown>, message = body.error) {
    super(message);
    this.name = "ToolError";
    this.body = { ...body, code: typeof body.code === "string" && body.code ? body.code : INTERNAL_ERROR };
  }
}

/**
 * A code written in the source must be one of TOOL_ERRORS, so that each has guidance. A code typed as string, which
 * arrives at run time such as from an editor view, is passed on as it is.
 */
export const toolError = <C extends string>(
  code: C & (string extends C ? unknown : ToolErrorCode),
  error: string,
  details: Record<string, unknown> = {},
) => new ToolError({ error, code, ...details });

/** Turns an exception into the body returned to the AI: a structured error as it is, any other error as its message. */
export function toolErrorBody(error: unknown): ToolErrorBody {
  if (error instanceof ToolError) return error.body;
  return { error: error instanceof Error ? error.message : String(error), code: INTERNAL_ERROR };
}
