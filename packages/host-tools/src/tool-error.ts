// The body of the errors that the MCP tools return to the AI. Like those of llm-tools, it is JSON of the form
// {error, code, ...}, and no layer between the host and the AI wraps it in a string again, so that the AI can choose its
// next step by code.

export type ToolErrorBody = { error: string; code: string } & Record<string, unknown>;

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

export const toolError = (code: string, error: string, details: Record<string, unknown> = {}) => new ToolError({ error, code, ...details });

/** Turns the content of an llm-tools ToolResult into an error. Content that is not JSON becomes the message as it is. */
export function toolResultError(content: string): ToolError {
  try {
    const body = JSON.parse(content) as unknown;
    if (body && typeof body === "object" && typeof (body as { error?: unknown }).error === "string")
      return new ToolError(body as { error: string });
  } catch {}
  return new ToolError({ error: content, code: INTERNAL_ERROR });
}

/** Turns an exception into the body returned to the AI: a structured error as it is, any other error as its message. */
export function toolErrorBody(error: unknown): ToolErrorBody {
  if (error instanceof ToolError) return error.body;
  return { error: error instanceof Error ? error.message : String(error), code: INTERNAL_ERROR };
}
