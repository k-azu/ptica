import { readFileSync } from "node:fs";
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

/** The names of the properties that a JSON Schema and the schemas inside it define. */
function propertyNames(value: unknown, names = new Set<string>()): Set<string> {
  if (Array.isArray(value)) for (const item of value) propertyNames(item, names);
  else if (value && typeof value === "object")
    for (const [key, child] of Object.entries(value)) {
      if (key === "properties" && child && typeof child === "object") for (const name of Object.keys(child)) names.add(name);
      propertyNames(child, names);
    }
  return names;
}

// Fields of results, such as the issues of inspect_slide, the errors and the state of a proposal, that SKILL.md tells
// agents about. No input schema defines them.
const RESULT_FIELDS = new Set([
  "acceptedProposal",
  "base",
  "cause",
  "change",
  "code",
  "comment",
  "conflicts",
  "custom",
  "declinedUnits",
  "droppedVariants",
  "error",
  "humanEdit",
  "nextBaseVersion",
  "outcomes",
  "replacedBy",
  "slides",
  "status",
  "suggestions",
  "withinInsets",
]);

describe("the skill that the extension installs for agents", () => {
  const skill = readFileSync(new URL("../../../skills/ptica/SKILL.md", import.meta.url), "utf8");
  // The identifier that starts each code span: a tool, an edit, or a field. Error codes and paths, which go on with "-"
  // or "/", are checked elsewhere or are examples.
  const names = new Set([...skill.matchAll(/`([^`\n]+)`/g)].flatMap(([, span]) => /^[A-Za-z_]\w*(?=$|[.[:\s])/.exec(span!) ?? []));
  const definitions = hostToolDefinitions(tools).tools;
  const catalog = schema({}) as { edits: { type: string }[] };
  const edits = new Set(catalog.edits.map(({ type }) => type));

  it("names only the tools that the MCP server lists", () => {
    const tools = [...names].filter((name) => name.includes("_"));
    expect(tools).toEqual(expect.arrayContaining(["list_documents", "read_deck", "propose_edits", "propose_image", "render_slide"]));
    expect(tools.filter((name) => !definitions.some((tool) => tool.name === name))).toEqual([]);
  });

  it("names only edits that get_edit_schema lists, and fields of their input or of results", () => {
    const fields = propertyNames(definitions.map((tool) => tool.inputSchema));
    for (const type of edits) propertyNames((schema({ type }) as { schema: unknown }).schema, fields);
    const others = [...names].filter((name) => !name.includes("_"));
    expect(others.filter((name) => edits.has(name))).toEqual(expect.arrayContaining(["replaceAllText", "addTable", "annotateImage"]));
    expect(others.filter((name) => !edits.has(name) && !fields.has(name) && !RESULT_FIELDS.has(name))).toEqual([]);
    // Each working example is one edit of propose_edits.
    const examples = [...skill.matchAll(/```json\n([\s\S]*?)```/g)].map(([, json]) => (JSON.parse(json!) as { type: string }).type);
    expect(examples.length).toBeGreaterThan(0);
    expect(examples.filter((type) => !edits.has(type))).toEqual([]);
  });
});
