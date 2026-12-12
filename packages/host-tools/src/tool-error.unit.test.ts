// An error that reaches the AI always carries a code, even when no layer classified it.
import { expect, it } from "vitest";
import { ToolError, toolErrorBody, toolResultError } from "./index.ts";

it("gives an unclassified error the internal-error code and keeps a structured one as it is", () => {
  expect(toolErrorBody(new Error("Request too large."))).toEqual({ error: "Request too large.", code: "internal-error" });
  expect(toolErrorBody("text")).toEqual({ error: "text", code: "internal-error" });
  expect(toolResultError("not JSON").body).toEqual({ error: "not JSON", code: "internal-error" });
  expect(toolResultError(JSON.stringify({ error: "older host" })).body.code).toBe("internal-error");
  expect(new ToolError({ error: "missing", code: "" }).body.code).toBe("internal-error");
  const stale = { error: "Use version 4.", code: "stale-base", version: 4 };
  expect(toolResultError(JSON.stringify(stale)).body).toEqual(stale);
  expect(toolErrorBody(new ToolError(stale))).toEqual(stale);
});
