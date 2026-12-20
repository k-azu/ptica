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
import { createDeckTools, createHostDeckTools, createProposalSession, DECK_TOOL_ERRORS, toolDefinitions } from "./index.ts";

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
  const propose = (edits: unknown[], extra: object = {}) =>
    tools.execute("propose_edits", { baseVersion: editor.version, label: "test", edits, ...extra });
  const text = (elementId: string, value: string) => ({ type: "setPlainText", elementId, text: value });

  const cases: [string, { content: string; isError: boolean }][] = [
    ["invalid-input", tools.execute("read_deck", { unknown: 1 })],
    ["invalid-input", tools.execute("read_deck", { elementId: "title", elementIds: ["title"] })],
    ["not-found", tools.execute("read_deck", { elementIds: ["missing"] })],
    ["invalid-input", tools.execute("read_deck", { slideId: "s1", elementIds: ["other"] })],
    ["not-found", tools.execute("read_deck", { elementId: "missing" })],
    ["not-found", tools.execute("read_deck", { slideId: "missing" })],
    ["proposal-unknown", tools.execute("read_deck", { proposalId: "missing" })],
    [
      "invalid-input",
      await tools.executeAsync(
        "read_deck",
        { unknown: 1 },
        async () => [],
        async () => undefined as never,
      ),
    ],
    ["invalid-input", tools.execute("propose_edits", {})],
    ["base-unavailable", tools.execute("propose_edits", { baseVersion: 99, label: "test", edits: [text("title", "x")] })],
    [
      "asset-not-imported",
      propose([
        {
          type: "insertAsset",
          index: 0,
          asset: { id: "a", kind: "image", mimeType: "image/png", uri: "asset:a", pixelWidth: 1, pixelHeight: 1 },
        },
      ]),
    ],
    ["invalid-input", propose([{ type: "updateContent", slideId: "s2", elementId: "title", x: 0 }])],
    ["invalid-input", propose([{ type: "noSuchEdit" }])],
    ["not-found", propose([text("missing", "x")])],
    // The same code as a layout whose height needs measurement, on a host without it.
    ["measurement-required", propose([{ type: "fitText", slideId: "s1" }])],
    ["invalid-input", tools.execute("get_extensions", { unknown: 1 })],
    ["invalid-input", tools.execute("propose_extension", {})],
    ["base-unavailable", tools.execute("propose_extension", { baseVersion: 99, command: "x", arguments: {}, label: "test" })],
    ["unknown-edit", tools.execute("propose_extension", { baseVersion: 0, command: "missing", arguments: {}, label: "test" })],
    ["invalid-input", tools.execute("get_edit_schema", { unknown: 1 })],
    ["invalid-input", tools.execute("get_edit_schema", { query: "title", type: "setPlainText" })],
    ["invalid-input", tools.execute("get_edit_schema", { command: "x", type: "setPlainText" })],
    ["invalid-input", tools.execute("get_edit_schema", { extension: "x", type: "setPlainText" })],
    ["unknown-edit", tools.execute("get_edit_schema", { extension: "missing" })],
    ["unknown-edit", tools.execute("get_edit_schema", { type: "noSuchEdit" })],
    ["unknown-tool", tools.execute("no_such_tool", {})],
  ];
  // A revision at an old version, and a proposal against content that a person changed after the read.
  const first = toolValue<{ proposalId: string }>(propose([text("title", "draft")]));
  editor.transact({ operations: [{ type: "setSlideProps", slideId: "s2", props: { notes: "later" } }] });
  cases.push(["stale-base", propose([text("title", "again")], { baseVersion: 0, proposalId: first.proposalId })]);
  tools.execute("read_deck", {});
  const read = editor.version;
  editor.transact({
    operations: [{ type: "setSlideProps", slideId: "s1", props: { notes: "person" } }],
  });
  cases.push(["edit-conflict", propose([{ type: "setSlideProps", slideId: "s1", props: { notes: "agent" } }], { baseVersion: read })]);

  for (const [code, result] of cases) expect(errorOf(result).code, errorOf(result).error).toBe(code);
  expect(Object.keys(DECK_TOOL_ERRORS)).toEqual(expect.arrayContaining(cases.map(([code]) => code)));
  // The agent reads the same guidance for a conflict as the list of codes gives.
  expect(errorOf(cases.at(-1)![1]).error).toBe(DECK_TOOL_ERRORS["edit-conflict"]);
});

it("names each state of a proposal with its own listed code", () => {
  const { editor, tools } = setup();
  const propose = (text: string, extra: object = {}, elementId = "title") =>
    toolValue(
      tools.execute("propose_edits", {
        baseVersion: editor.version,
        label: text,
        edits: [{ type: "setPlainText", elementId, text }],
        ...extra,
      }),
    ).proposalId as string;
  // Every proposal but this one changes the same title, so the accepted one conflicts with the last.
  const pending = propose("pending", {}, "other");
  const replaced = propose("replaced");
  propose("revision", { proposalId: replaced });
  const rejected = propose("rejected");
  tools.reject(rejected);
  const accepted = propose("accepted");
  const conflicted = propose("conflicted");
  expect(tools.accept(accepted).ok).toBe(true);
  const codes = [pending, conflicted, accepted, rejected, replaced, "p999"].map((id) => tools.proposalError(id).body.code);
  expect(codes).toEqual([
    "proposal-pending",
    "proposal-conflicted",
    "proposal-accepted",
    "proposal-rejected",
    "proposal-replaced",
    "proposal-unknown",
  ]);
  expect(Object.keys(DECK_TOOL_ERRORS)).toEqual(expect.arrayContaining(codes));
});

it("answers an unknown edit type with the commands and operations an agent can send", () => {
  const { tools } = setup();
  tools.execute("read_deck", {});
  const result = toolError<{ diagnostics: { message: string; path: unknown[] }[] }>(
    tools.execute("propose_edits", { baseVersion: 0, label: "test", edits: [{ type: "insertTextBox" }] }),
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
  const propose = toolDefinitions().find((t) => t.name === "propose_edits")!;
  expect(JSON.stringify(propose.input_schema)).not.toContain('"insertAsset"');
  expect(JSON.stringify(propose.input_schema)).toContain('"deleteAsset"');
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
  for (const name of ["read_deck", "get_edit_schema", "get_extensions", "propose_edits", "propose_extension"])
    for (const input of inputs) expect(errorOf(tools.execute(name, input)).code, `${name} ${JSON.stringify(input)}`).toBe("invalid-input");
  // A tool that only reads takes missing arguments as none. A proposal needs its arguments.
  for (const input of [undefined, null]) {
    expect(tools.execute("read_deck", input).isError).toBe(false);
    expect(errorOf(tools.execute("propose_edits", input)).code).toBe("invalid-input");
  }
  for (const name of ["__proto__", "constructor", "toString", "hasOwnProperty"])
    expect(errorOf(tools.execute(name, {})).code).toBe("unknown-tool");
  expect(Object.prototype).not.toHaveProperty("polluted");
});

it("names the code of a proposal session used before it has an editor", () => {
  const session = createProposalSession();
  expect(() => session.tools).toThrow(expect.objectContaining({ name: "OperationError", code: "not-ready" }));
  expect(() => session.reject("p1")).toThrow(expect.objectContaining({ name: "OperationError", code: "not-ready" }));
});

it("names the code of a decision that a host's accept in progress refuses", () => {
  // A host reaches these errors through the tools, which throw a DeckToolError with the code in its body.
  const refused = (code: string) => expect.objectContaining({ name: "DeckToolError", body: expect.objectContaining({ code }) });
  const { editor } = setup();
  const host = createHostDeckTools(editor);
  const proposed = host.tools.execute("propose_edits", {
    baseVersion: editor.version,
    label: "test",
    edits: [{ type: "setPlainText", elementId: "title", text: "x" }],
  });
  const id = toolValue<{ proposalId: string }>(proposed).proposalId;
  const acceptance = host.beginAccept(id);
  expect(() => host.beginAccept(id)).toThrow(refused("proposal-busy"));
  expect(() => host.tools.reject(id)).toThrow(refused("proposal-busy"));
  acceptance.release();
  // A commit after the release is a mistake of the host, not a refusal for the AI.
  expect(() => acceptance.commit(host.tools.proposal(id))).toThrow(
    expect.objectContaining({ name: "OperationError", code: "accept-ended" }),
  );
});
