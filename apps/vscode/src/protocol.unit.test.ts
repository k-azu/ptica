import { expect, it } from "vitest";
import { replyError, viewError } from "./protocol.ts";

it("passes an editor view error's message and code to the extension", () => {
  expect(replyError(viewError("editor-composing", "Finish the composition."))).toEqual({
    error: "Finish the composition.",
    code: "editor-composing",
  });
  expect(replyError(new TypeError("Bad value."))).toEqual({ error: "Bad value." });
  expect(replyError("Plain")).toEqual({ error: "Plain" });
});
