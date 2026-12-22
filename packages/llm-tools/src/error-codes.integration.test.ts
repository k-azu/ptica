// Every error from the tools names a code. The published skill tells agents to branch on it, and hosts pass it through.
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  Editor,
} from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { toolError, toolValue } from "../../../tests/fixtures/tool-results.ts";
import { createDeckTools, DECK_TOOL_ERRORS, toolDefinitions } from "./index.ts";

function setup() {
  const deck = createEmptyDeck();
  const box = (id: string) => createTextBox(id, createFrame(0, 0, 1000, 500), createTextBody([createParagraph([createTextRun(id)])]));
  deck.slides.push(createSlide("s1", [box("title")]), createSlide("s2", [box("other")]));
  const editor = new Editor(deck);
  return { editor, tools: createDeckTools(editor) };
}
const errorOf = (result: { content: string; isError: boolean }) => {
  expect(result.isError).toBe(true);
  return toolError<{ error: string; code: string }>(result);
};

it("names a code for each way a call can fail", async () => {
  const { editor, tools } = setup();
  tools.execute("read_deck", {});
  const editDeck = (edits: unknown[], extra: object = {}) =>
    tools.execute("edit_deck", { baseVersion: editor.version, title: "test", edits, ...extra });
  const text = (elementId: string, value: string) => ({ type: "setPlainText", elementId, text: value });

  const cases: [string, { content: string; isError: boolean }][] = [
    ["invalid-input", tools.execute("read_deck", { unknown: 1 })],
    ["invalid-input", tools.execute("read_deck", { elementId: "title", elementIds: ["title"] })],
    ["not-found", tools.execute("read_deck", { elementIds: ["missing"] })],
    ["invalid-input", tools.execute("read_deck", { slideId: "s1", elementIds: ["other"] })],
    ["not-found", tools.execute("read_deck", { elementId: "missing" })],
    ["not-found", tools.execute("read_deck", { slideId: "missing" })],
    ["invalid-input", await tools.executeAsync("read_deck", { unknown: 1 }, {})],
    ["change-unknown", tools.execute("revert_change", { changeId: "missing" })],
    ["change-unknown", editDeck([text("title", "x")], { changeId: "missing" })],
    ["invalid-input", tools.execute("revert_change", {})],
    ["invalid-input", tools.execute("edit_deck", {})],
    ["base-unavailable", tools.execute("edit_deck", { baseVersion: 99, title: "test", edits: [text("title", "x")] })],
    [
      "asset-not-imported",
      editDeck([
        {
          type: "insertAsset",
          index: 0,
          asset: { id: "a", kind: "image", mimeType: "image/png", uri: "asset:a", pixelWidth: 1, pixelHeight: 1 },
        },
      ]),
    ],
    ["invalid-input", editDeck([{ type: "updateContent", slideId: "s2", elementId: "title", x: 0 }])],
    ["invalid-input", editDeck([{ type: "noSuchEdit" }])],
    ["not-found", editDeck([text("missing", "x")])],
    // The same code as a layout whose height needs measurement, on a host without it.
    ["measurement-required", editDeck([{ type: "fitText", slideId: "s1" }])],
    ["invalid-input", tools.execute("get_extensions", { unknown: 1 })],
    ["invalid-input", tools.execute("run_extension_command", {})],
    ["base-unavailable", tools.execute("run_extension_command", { baseVersion: 99, command: "x", arguments: {}, title: "test" })],
    ["unknown-edit", tools.execute("run_extension_command", { baseVersion: 0, command: "missing", arguments: {}, title: "test" })],
    ["invalid-input", tools.execute("get_edit_schema", { unknown: 1 })],
    ["invalid-input", tools.execute("get_edit_schema", { query: "title", type: "setPlainText" })],
    ["invalid-input", tools.execute("get_edit_schema", { command: "x", type: "setPlainText" })],
    ["invalid-input", tools.execute("get_edit_schema", { extension: "x", type: "setPlainText" })],
    ["unknown-edit", tools.execute("get_edit_schema", { extension: "missing" })],
    ["unknown-edit", tools.execute("get_edit_schema", { type: "noSuchEdit" })],
    ["unknown-tool", tools.execute("no_such_tool", {})],
  ];
  const first = toolValue<{ changeId: string }>(editDeck([text("title", "draft")]));
  cases.push(["not-found", tools.execute("revert_change", { changeId: first.changeId, slideIds: ["s1", "s2"] })]);
  tools.execute("read_deck", {});
  const read = editor.version;
  editor.transact({
    operations: [{ type: "setSlideProps", slideId: "s1", props: { notes: "person" } }],
  });
  cases.push(["edit-conflict", editDeck([{ type: "setSlideProps", slideId: "s1", props: { notes: "agent" } }], { baseVersion: read })]);

  for (const [code, result] of cases) expect(errorOf(result).code, errorOf(result).error).toBe(code);
  expect(Object.keys(DECK_TOOL_ERRORS)).toEqual(expect.arrayContaining(cases.map(([code]) => code)));
});

it("answers an unknown edit type with the commands and operations an agent can send", () => {
  const { tools } = setup();
  tools.execute("read_deck", {});
  const result = toolError<{ diagnostics: { message: string; path: unknown[] }[] }>(
    tools.execute("edit_deck", { baseVersion: 0, title: "test", edits: [{ type: "insertTextBox" }] }),
  );
  const [diagnostic] = result.diagnostics;
  expect(diagnostic!.path).toEqual(["edits", 0, "type"]);
  expect(diagnostic!.message).toContain('Unknown edit type "insertTextBox"');
  expect(diagnostic!.message).toMatch(/\baddContent\b/);
  expect(diagnostic!.message).toMatch(/\bsetElementProps\b/);
  expect(diagnostic!.message).not.toMatch(/\binsertAsset\b/);
});

it("does not advertise insertAsset, which agents cannot use to register an image", () => {
  const { tools } = setup();
  const editDeck = toolDefinitions().find((t) => t.name === "edit_deck")!;
  expect(JSON.stringify(editDeck.input_schema)).not.toContain('"insertAsset"');
  expect(JSON.stringify(editDeck.input_schema)).toContain('"deleteAsset"');
  const catalog = toolValue<{ edits: { type: string }[] }>(tools.execute("get_edit_schema", {}));
  expect(catalog.edits.map((e) => e.type)).not.toContain("insertAsset");
  expect(catalog.edits.map((e) => e.type)).toContain("deleteAsset");
  const search = toolValue<{
    matches: { type: string }[];
  }>(tools.execute("get_edit_schema", { query: "register an image asset" }));
  expect(search.matches.map((m) => m.type)).not.toContain("insertAsset");
  // Asked for by name, it is still described, with the way to place an image.
  expect(tools.execute("get_edit_schema", { type: "insertAsset" }).isError).toBe(false);
});

it("answers input that is not an object and tool names that every object has with an input error", () => {
  const { tools } = setup();
  const inputs = [0, "", [], JSON.parse('{"__proto__":{"polluted":true}}'), JSON.parse('{"constructor":{"prototype":{"polluted":true}}}')];
  for (const name of ["read_deck", "get_edit_schema", "get_extensions", "edit_deck", "revert_change", "run_extension_command"])
    for (const input of inputs) expect(errorOf(tools.execute(name, input)).code, `${name} ${JSON.stringify(input)}`).toBe("invalid-input");
  // A tool that only reads takes missing arguments as none. An edit needs its arguments.
  for (const input of [undefined, null]) {
    expect(tools.execute("read_deck", input).isError).toBe(false);
    expect(errorOf(tools.execute("edit_deck", input)).code).toBe("invalid-input");
  }
  for (const name of ["__proto__", "constructor", "toString", "hasOwnProperty"])
    expect(errorOf(tools.execute(name, {})).code).toBe("unknown-tool");
  expect(Object.prototype).not.toHaveProperty("polluted");
});
