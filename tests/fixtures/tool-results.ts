// Reads the result of a tool of @ptica/llm-tools as an agent receives it: JSON text and whether the call failed. A test
// says which of the two it expects, so a call that went the other way fails with the text that the agent got.

/** The result of DeckTools.execute and executeAsync. */
interface ToolResult {
  content: string;
  isError: boolean;
}

/** What JSON.parse returns, for a test that reads a few fields of a result without declaring its whole shape. */
type Json = ReturnType<typeof JSON.parse>;

/** The value of a call that succeeded. T declares the fields that the test reads. */
export function toolValue<T = Json>(result: ToolResult): T {
  if (result.isError) throw new Error(`Expected the call to succeed, but it failed: ${result.content}`);
  return JSON.parse(result.content) as T;
}

/** The error of a call that failed: its message and code, and the details that tell the agent what to do. */
export function toolError<T extends object = Record<string, Json>>(result: ToolResult): { error: string; code: string } & T {
  if (!result.isError) throw new Error(`Expected the call to fail, but it succeeded: ${result.content.slice(0, 500)}`);
  return JSON.parse(result.content) as { error: string; code: string } & T;
}
