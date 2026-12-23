// The text that an agent receives from edit_deck, read_deck, inspect_slide and render_slide, through the conversion of the
// shipped MCP server. Every result starts with the version, so that an agent finds it in the same place.
import { Editor } from "@ptica/extension-office/app-api";
import { createEmptyDeck, createSlide } from "@ptica/extension-office/model";
import { callHostTool, DocumentSession, type HostDocument, type HostWorkspace } from "@ptica/host-tools";
import { createDeckTools } from "@ptica/llm-tools";
import { expect, it } from "vitest";
import { documentExtensions, documentSdk } from "./extensions.ts";
import { type McpContent, toolContent } from "./mcp-content.ts";

const DOCUMENT = "file:///workspace/deck.ptica";

function setup() {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s1"), createSlide("s2"));
  const session = new DocumentSession(documentSdk(), deck, async () => true);
  const host: HostDocument = {
    session,
    settle: async () => {},
    measure: async () => [],
    // Hosts repeat the version that they were given, which the result states once.
    inspect: async (_deck, _slideId, version) => ({ version, issues: [], textMeasured: true }),
    render: async (_deck, slideId, version) => ({ version, mimeType: "image/png", data: slideId }),
    listFonts: async () => ({ fonts: [] }),
    layout: async () => ({ operations: [], staged: [] }),
    stageImage: async () => {
      throw new Error("No images in this test.");
    },
    releaseImage: () => {},
  };
  const workspace: HostWorkspace = {
    reference: createDeckTools(new Editor(createEmptyDeck(), { extensions: documentExtensions() })),
    listDocuments: async () => ({ documents: [{ document: DOCUMENT }] }),
    createDocument: async (input) => input,
    openDocument: async (document) => ({ document }),
    document: async () => host,
  };
  /** The content that the agent receives for a call. */
  const call = async (name: string, args: Record<string, unknown>) =>
    toolContent(name, await callHostTool(workspace, name, { document: DOCUMENT, ...args })).content;
  return { call };
}

const text = (content: McpContent[], index = 0) => {
  const block = content[index];
  if (block?.type !== "text") throw new Error(`Expected text at ${index}: ${JSON.stringify(content)}`);
  return JSON.parse(block.text) as Record<string, unknown>;
};
const edit = (id: string) => ({ type: "addTextBox", slideId: "s1", id, rect: { x: 10, y: 10, width: 200, height: 40 }, text: id });

it("states the version first in edit_deck, revert_change, read_deck, inspect_slide and render_slide", async () => {
  const { call } = setup();
  const edited = text(await call("edit_deck", { baseVersion: 0, title: "First", edits: [edit("a")] }));
  expect(Object.entries(edited).slice(0, 2)).toEqual([
    ["version", 1],
    ["changeId", expect.any(String)],
  ]);
  for (const [name, args] of [
    ["read_deck", { slideId: "s1" }],
    ["inspect_slide", { slideId: "s1" }],
    ["render_slide", { slideId: "s1" }],
    ["inspect_slide", {}],
    ["render_slide", { slideIds: ["s1", "s2"] }],
  ] as const)
    expect(Object.entries(text(await call(name, args)))[0], name).toEqual(["version", 1]);
  expect(Object.entries(text(await call("revert_change", { changeId: edited.changeId })))[0]).toEqual(["version", 2]);
});

it("gives each image of render_slide the text of its slide, without the image data", async () => {
  const { call } = setup();
  const one = await call("render_slide", { slideId: "s1" });
  expect(one).toEqual([
    { type: "text", text: JSON.stringify({ version: 0, slideId: "s1", issues: [] }) },
    { type: "image", mimeType: "image/png", data: "s1" },
  ]);
  const both = await call("render_slide", { slideIds: ["s1", "s2"] });
  expect(both).toEqual([
    { type: "text", text: JSON.stringify({ version: 0, slideIds: ["s1", "s2"] }) },
    { type: "text", text: JSON.stringify({ slideId: "s1", issues: [] }) },
    { type: "image", mimeType: "image/png", data: "s1" },
    { type: "text", text: JSON.stringify({ slideId: "s2", issues: [] }) },
    { type: "image", mimeType: "image/png", data: "s2" },
  ]);
});
