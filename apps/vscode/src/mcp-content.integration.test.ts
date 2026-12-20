// The text that an agent receives from propose_edits, read_deck, inspect_slide and render_slide, through the conversion
// of the shipped MCP server. The tools state the version and the proposal in the same order, so that an agent finds them
// in the same place, and status is always the state of the proposal.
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
    editor: session.editor,
    tools: session.tools,
    proposal: (id) => session.proposal(id),
    prepareProposal: (id) => session.prepareProposal(id),
    // Hosts repeat the version that they were given, which the result states once.
    inspect: async (_deck, _slideId, version) => ({ version, issues: [], textMeasured: true }),
    render: async (_deck, slideId, version) => ({ version, mimeType: "image/png", data: slideId }),
    listFonts: async () => ({ fonts: [] }),
    layout: async () => ({ operations: [], staged: [] }),
    stageImage: async () => {
      throw new Error("No images in this test.");
    },
    releaseImage: () => {},
    proposed: async () => {},
  };
  const workspace: HostWorkspace = {
    reference: createDeckTools(new Editor(createEmptyDeck(), { extensions: documentExtensions() })),
    listDocuments: async () => ({ documents: [{ document: DOCUMENT }] }),
    createDocument: async (input) => input,
    openDocument: async (document) => ({ document }),
    document: async () => host,
    proposalDocument: () => DOCUMENT,
  };
  /** The content that the agent receives for a call. */
  const call = async (name: string, args: Record<string, unknown>) =>
    toolContent(name, await callHostTool(workspace, name, { document: DOCUMENT, ...args })).content;
  return { session, call };
}

const text = (content: McpContent[], index = 0) => {
  const block = content[index];
  if (block?.type !== "text") throw new Error(`Expected text at ${index}: ${JSON.stringify(content)}`);
  return JSON.parse(block.text) as Record<string, unknown>;
};
const edit = (id: string) => ({ type: "addTextBox", slideId: "s1", id, rect: { x: 10, y: 10, width: 200, height: 40 }, text: id });

it("states the version and the proposal first, in the same order, in propose_edits, read_deck, inspect_slide and render_slide", async () => {
  const { session, call } = setup();
  const first = text(await call("propose_edits", { baseVersion: 0, label: "First", edits: [edit("a")] }));
  const pending = { version: 0, proposalId: first.proposalId, status: "pending" };
  expect(Object.entries(first).slice(0, 3)).toEqual(Object.entries(pending));
  for (const [name, args] of [
    ["read_deck", { slideId: "s1" }],
    ["inspect_slide", { slideId: "s1" }],
    ["render_slide", { slideId: "s1" }],
    ["inspect_slide", {}],
    ["render_slide", { slideIds: ["s1", "s2"] }],
  ] as const) {
    const head = text(await call(name, { ...args, proposalId: first.proposalId }));
    expect(Object.entries(head).slice(0, 3), name).toEqual(Object.entries(pending));
  }

  const revised = text(await call("propose_edits", { baseVersion: 0, proposalId: first.proposalId, label: "Revised", edits: [edit("b")] }));
  await session.accept(revised.proposalId as string);
  const later = text(await call("propose_edits", { baseVersion: 1, label: "Later", edits: [edit("c")] }));
  await session.accept(later.proposalId as string);
  // The accepted revision, read by the ID that it replaced, after the document moved on to version 2.
  const accepted = {
    proposalId: revised.proposalId,
    status: "accepted",
    followedFrom: first.proposalId,
    acceptedVersion: 1,
    nextBaseVersion: 2,
  };
  const read = text(await call("read_deck", { slideId: "s1", proposalId: first.proposalId }));
  expect(Object.entries(read).slice(0, 6)).toEqual(Object.entries({ version: 2, ...accepted }));
  for (const [name, args] of [
    ["inspect_slide", { slideId: "s1" }],
    ["render_slide", { slideId: "s1" }],
    ["render_slide", { slideIds: ["s1", "s2"] }],
  ] as const) {
    const head = text(await call(name, { ...args, proposalId: first.proposalId }));
    // inspect_slide and render_slide show the accepted version and name the current one.
    expect(Object.entries(head).slice(0, 7), name).toEqual(Object.entries({ version: 1, latestVersion: 2, ...accepted }));
  }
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
