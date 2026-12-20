import { Editor } from "@ptica/extension-office/app-api";
import { createEmptyDeck } from "@ptica/extension-office/model";
import { hostToolDefinitions } from "@ptica/host-tools";
import { createDeckTools } from "@ptica/llm-tools";
import { describe, expect, it } from "vitest";
import { toolValue } from "../../../tests/fixtures/tool-results.ts";
import { documentExtensions } from "./extensions.ts";

// @ptica/host-tools checks its own descriptions with the Office extension only. The catalog that this extension ships
// also describes Vega-Lite and the example extensions, so check it with the same extensions.
const tools = createDeckTools(new Editor(createEmptyDeck(), { extensions: documentExtensions() }));

function nonEnglishDescriptions(value: unknown): string[] {
  if (!value || typeof value !== "object") return [];
  return Object.entries(value).flatMap(([key, child]) => {
    if (key === "description" && typeof child === "string")
      return /[\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Han}]/u.test(child) ? [child] : [];
    return nonEnglishDescriptions(child);
  });
}
const schema = (args: Record<string, unknown>) => toolValue<unknown>(tools.execute("get_edit_schema", args));

describe("the MCP documentation of the shipped extensions", () => {
  const catalog = schema({}) as {
    edits: { type: string }[];
    creatable: { extension: string }[];
    commands: { arguments: { command: string } }[];
  };
  it("lists the extensions of the VS Code extension and describes them in English", () => {
    expect(catalog.creatable.map(({ extension }) => extension)).toEqual(expect.arrayContaining(["ptica:vega-lite"]));
    expect(nonEnglishDescriptions(hostToolDefinitions(tools))).toEqual([]);
    expect(nonEnglishDescriptions(catalog)).toEqual([]);
  });
  const lookups = [
    ...catalog.edits.map(({ type }) => ({ name: type, args: { type } })),
    ...catalog.creatable.map(({ extension }) => ({ name: extension, args: { extension } })),
    ...catalog.commands.map(({ arguments: args }) => ({ name: args.command, args })),
  ];
  it.each(lookups)("documents $name in English", ({ args }) => {
    expect(nonEnglishDescriptions(schema(args))).toEqual([]);
  });
});
