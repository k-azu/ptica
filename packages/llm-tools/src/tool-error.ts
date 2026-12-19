// The errors of the tools. Inside the tools, and from them to a host, an error is a DeckToolError. It becomes JSON of the
// form {error, ..., code} only where a result leaves for a language model, so that the agent can choose its next step by
// code.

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
