// An error that reaches the AI always carries a code, even when no layer classified it.
import { readFileSync } from "node:fs";
import { expect, it } from "vitest";
import { TOOL_ERRORS, ToolError, toolErrorBody } from "./index.ts";

it("gives an unclassified error the internal-error code and keeps a structured one as it is", () => {
  expect(toolErrorBody(new Error("Request too large."))).toEqual({ error: "Request too large.", code: "internal-error" });
  expect(toolErrorBody("text")).toEqual({ error: "text", code: "internal-error" });
  expect(new ToolError({ error: "older host" }).body.code).toBe("internal-error");
  expect(new ToolError({ error: "missing", code: "" }).body.code).toBe("internal-error");
  const stale = { error: "Use version 4.", code: "stale-base", version: 4 };
  expect(toolErrorBody(new ToolError(stale))).toEqual(stale);
});

it("lists every code that the skill tells agents about, with guidance for each code", () => {
  const skill = readFileSync(new URL("../../../skills/ptica/SKILL.md", import.meta.url), "utf8");
  const named = [...skill.matchAll(/`([a-z]+(?:-[a-z]+)+)`/gu)].map(([, code]) => code!);
  expect(named).toEqual(expect.arrayContaining(["proposal-replaced", "invalid-input", "internal-error"]));
  expect(named.filter((code) => !Object.hasOwn(TOOL_ERRORS, code))).toEqual([]);
  for (const [code, guidance] of Object.entries(TOOL_ERRORS)) expect(guidance, code).toMatch(/^[A-Z][^\n]+\.$/u);
});
