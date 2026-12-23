import { officeExtension } from "@ptica/extension-office";
import type { ExtensionRegistry } from "@ptica/extension-office/app-api";
import { Editor } from "@ptica/extension-office/app-api";
// MCPの共通層を、描画・計測を置き換えたホストと実際の文書セッションで通す。
// VSCodeの拡張ホストと評価の頭なしページは同じ層を使うので、ここで公開定義と誤りの形を固定する。
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type Operation,
  points,
  type Section,
} from "@ptica/extension-office/model";
import { createDeckTools } from "@ptica/llm-tools";
import { createSlideSdk } from "@ptica/sdk";
import { Ajv2020 } from "ajv/dist/2020.js";
import { describe, expect, it } from "vitest";
import { toolValue } from "../../../tests/fixtures/tool-results.ts";
import { TOOL_ERRORS } from "./error-codes.ts";
import { callHostTool, type HostDocument, type HostWorkspace, hostToolDefinitions } from "./host-tools.ts";
import { DocumentSession } from "./session.ts";
import { ToolError, toolErrorBody } from "./tool-error.ts";

const sdk = createSlideSdk(officeExtension);

const DOCUMENT = "file:///workspace/deck.ptica";
// 文書を指定しない操作の説明に使う道具。状態を持たないので全テストで共有する。
const reference = createDeckTools(new Editor(createEmptyDeck(), { extensions: sdk.extensions as unknown as ExtensionRegistry }));

function setup(options: { changeId?: () => string; uri?: string; sections?: Section[] } = {}) {
  const uri = options.uri ?? DOCUMENT;
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s1"), createSlide("s2"));
  if (options.sections) deck.sections = options.sections;
  const staged = new Set<string>();
  const session = new DocumentSession(sdk, deck, async () => true, options.changeId ? { changeId: options.changeId } : {});
  const rendered: string[] = [];
  const host: HostDocument = {
    session,
    settle: async () => {},
    measure: async () => [],
    inspect: async () => ({ issues: [] }),
    render: async (_deck, slideId, version) => {
      rendered.push(`${slideId}@${version}`);
      return { mimeType: "image/png", data: "AA==" };
    },
    listFonts: async (families) => ({ fonts: families ?? [] }),
    layout: async () => ({ operations: [], staged: [] }),
    stageImage: async (path) => {
      if (!["images/photo.png", "images/logo.png"].includes(path)) throw new Error(`Image file not found: ${path}`);
      const id = `image-${staged.size + 1}`;
      staged.add(id);
      return { raster: { id, kind: "image", uri: `asset:${id}`, mimeType: "image/png", pixelWidth: 200, pixelHeight: 100 } };
    },
    releaseImage: (id) => staged.delete(id),
  };
  const workspace: HostWorkspace = {
    reference,
    listDocuments: async () => ({ documents: [{ document: uri }] }),
    createDocument: async (input) => input,
    openDocument: async (document) => ({ document }),
    document: async (requested) => {
      if (requested !== uri) throw new ToolError({ error: "対象文書を開いてください", code: "document-not-open" });
      return host;
    },
  };
  const call = (name: string, args: Record<string, unknown> = {}) =>
    callHostTool(workspace, name, name === "get_edit_schema" ? args : { document: uri, ...args });
  return { session, host, workspace, staged, rendered, call };
}

/** 失敗した呼び出しの、AIへ返す本文。 */
async function failure(promise: Promise<unknown>) {
  const error = await promise.then(
    () => undefined,
    (e: unknown) => e,
  );
  expect(error).toBeInstanceOf(ToolError);
  const { body } = error as ToolError;
  expect(Object.keys(TOOL_ERRORS), body.error).toContain(body.code);
  return body;
}

it("offers the tools of the host and of llm-tools in one list, and requires the document of every tool that uses one", () => {
  const { tools } = hostToolDefinitions(reference);
  expect(tools.map((t) => t.name).sort()).toEqual(
    [
      "create_document",
      "get_edit_schema",
      "get_extensions",
      "inspect_slide",
      "list_documents",
      "list_fonts",
      "open_document",
      "edit_deck",
      "insert_image",
      "read_deck",
      "render_slide",
      "revert_change",
      "run_extension_command",
    ].sort(),
  );
  for (const tool of tools) {
    const required = (tool.inputSchema.required as string[] | undefined) ?? [];
    const needsDocument = !["get_edit_schema", "list_documents", "create_document"].includes(tool.name);
    expect(required.includes("document"), tool.name).toBe(needsDocument);
  }
});

it("誤りはllm-toolsの構造を保ち、ホストの誤りにもcodeを付ける", async () => {
  const { call, workspace } = setup();
  const read = (await call("read_deck")) as { version: number };
  expect(await failure(callHostTool(workspace, "read_deck", { document: "file:///other.ptica" }))).toMatchObject({
    code: "document-not-open",
  });
  expect(await failure(callHostTool(workspace, "read_deck", {}))).toMatchObject({ code: "invalid-input" });
  // A tool that does not exist is reported with the names of every tool, with or without a document.
  const names = hostToolDefinitions(reference).tools.map((tool) => tool.name);
  for (const unknown of [call("missing_tool"), callHostTool(workspace, "missing_tool", {})])
    expect(await failure(unknown)).toMatchObject({ code: "unknown-tool", tools: names });
  expect(await failure(call("render_slide", { slideId: "s1", version: read.version + 1 }))).toMatchObject({
    code: "stale-version",
    version: read.version,
  });
  expect(await failure(call("render_slide", { slideIds: ["s1", "missing"] }))).toMatchObject({
    code: "not-found",
    slideIds: ["missing"],
  });
  expect(await failure(call("inspect_slide", { slideId: "s1", width: 640 }))).toMatchObject({ code: "invalid-input" });
  expect(await failure(call("get_edit_schema", { type: "addChart" }))).toMatchObject({
    alternatives: [expect.objectContaining({ type: "addContent" })],
  });
  expect(
    await failure(call("insert_image", { baseVersion: read.version + 1, slideId: "s1", path: "images/photo.png", title: "Photo" })),
  ).toMatchObject({
    code: "base-unavailable",
  });
});

it("shows an edit at once, and draws several slides from one version", async () => {
  const { call, session, host, rendered } = setup();
  await call("edit_deck", { baseVersion: 0, title: "Notes", edits: [{ type: "setSpeakerNotes", slideId: "s1", text: "a" }] });
  const { inspect } = host;
  // The person edits while the first slide is drawn.
  host.inspect = async (...args) => {
    if (!rendered.length) await session.apply([{ type: "setSlideProps", slideId: "s2", props: { notes: "person" } }], 1);
    return inspect(...args);
  };
  const all = (await call("render_slide", {})) as { version: number; slides: { slideId: string }[] };
  expect(all).toMatchObject({ version: 1, latestVersion: 2 });
  expect(all.slides.map((s) => s.slideId)).toEqual(["s1", "s2"]);
  expect(rendered).toEqual(["s1@1", "s2@1"]);
});

it("waits for the person before a call, and again before it writes", async () => {
  const { call, session, host } = setup();
  const order: string[] = [];
  host.settle = async () => {
    // The person finishes a word while the first wait lasts, which the call then reads.
    if (!order.length) await session.apply([{ type: "setSlideProps", slideId: "s2", props: { notes: "person" } }], 0);
    order.push("settle");
  };
  host.measure = async () => {
    order.push("measure");
    return [];
  };
  const table = { type: "addTable", slideId: "s1", id: "t", rect: { x: 0, y: 0, width: 100, height: 40 }, rows: 1, columns: 1 };
  await call("edit_deck", { baseVersion: 1, title: "Table", edits: [table] });
  expect(order).toEqual(["settle", "measure", "settle"]);
  host.settle = async () => {
    throw new ToolError({ error: "The user is composing text.", code: "editor-busy" });
  };
  expect(await failure(call("read_deck"))).toMatchObject({ code: "editor-busy" });
});

it("takes the version of a picture or an inspection as a base, but only a picture for a read of what the person changed", async () => {
  const { session, host, call } = setup();
  const label = (id: string, text: string) =>
    createTextBox(id, createFrame(0, 0, 100000, 100000), createTextBody([createParagraph([createTextRun(text)])]));
  const person = (...operations: Operation[]) => session.apply(operations, session.editor.version);
  await person({ type: "insertElement", slideId: "s1", parentId: null, index: 0, element: label("t1", "text") });
  await call("read_deck");
  await person({ type: "setElementProps", elementId: "t1", props: { name: "person" } });
  const write = (baseVersion: number) =>
    call("edit_deck", { baseVersion, title: "x", edits: [{ type: "setPlainText", elementId: "t1", text: "agent" }] });
  // The person goes on in another slide while the host works for the call.
  const meanwhile = () => person({ type: "setSlideProps", slideId: "s2", props: { notes: `${session.editor.version}` } });
  host.inspect = async () => {
    await meanwhile();
    return { issues: [] };
  };
  const inspected = (await call("inspect_slide", { slideId: "s1" })) as { version: number };
  expect(inspected.version).toBeLessThan(session.editor.version);
  expect(await failure(write(inspected.version))).toMatchObject({
    code: "edit-conflict",
    conflicts: [{ target: "element:t1" }],
    read: [{ tool: "read_deck", arguments: { elementIds: ["t1"] } }],
  });
  const other = (await call("render_slide", { slideId: "s2" })) as { version: number };
  expect(await failure(write(other.version))).toMatchObject({ code: "edit-conflict" });
  const drawn = (await call("render_slide", { slideId: "s1" })) as { version: number };
  expect(await write(drawn.version)).toMatchObject({ changes: { elements: ["t1"] } });
});

it("render_slide draws one slide of a document with sections", async () => {
  const { call, host } = setup({
    sections: [
      { id: "first", name: "First", slideIds: ["s1"] },
      { id: "second", name: "Second", slideIds: ["s2"] },
    ],
  });
  // The renderer of a host checks the document it receives before it draws the slide, as the SDK does.
  host.render = async (deck) => {
    sdk.storeDocument(deck);
    return { mimeType: "image/png", data: "AA==" };
  };
  expect(await call("render_slide", { slideId: "s2" })).toMatchObject({ slideId: "s2", data: "AA==" });
  const all = (await call("render_slide", {})) as { slides: { slideId: string; data: string }[] };
  expect(all.slides).toMatchObject([
    { slideId: "s1", data: "AA==" },
    { slideId: "s2", data: "AA==" },
  ]);
});

it("edit_deck sends the layout host a valid document when the deck has sections", async () => {
  const { call, host } = setup({
    sections: [
      { id: "first", name: "First", slideIds: ["s1"] },
      { id: "second", name: "Second", slideIds: ["s2"] },
    ],
  });
  // The layout host of an app checks the document it receives before it measures, as the SDK does.
  const sent: string[][] = [];
  host.layout = async (deck) => {
    sdk.storeDocument(deck);
    sent.push(deck.slides.map((slide) => slide.id));
    return { operations: [], staged: [] };
  };
  await call("edit_deck", { baseVersion: 0, title: "Reflow", edits: [{ type: "reflowSlide", slideId: "s2" }] });
  await call("edit_deck", {
    baseVersion: 0,
    title: "Text",
    edits: [{ type: "addContent", slideId: "s1", content: { type: "text", id: "t", text: "Title", width: 100 } }],
  });
  expect(sent).toEqual([["s2"], []]);
});

it("lets go of the images that a call read, whether it applied them or not", async () => {
  const { call, staged, session } = setup();
  const image = {
    type: "addContent",
    slideId: "s1",
    content: { type: "image", id: "pic", path: "images/photo.png", x: 0, y: 0, width: 100, height: 50 },
  };
  expect(
    await failure(call("insert_image", { baseVersion: 0, slideId: "s1", path: "images/photo.png", title: "Photo", changeId: "c404" })),
  ).toMatchObject({
    code: "change-unknown",
  });
  const edits = [image, { type: "deleteElement", elementId: "missing" }];
  expect(await failure(call("edit_deck", { baseVersion: 0, title: "画像", edits }))).toMatchObject({
    error: expect.stringContaining("missing"),
  });
  const unread = { ...image, content: { ...image.content, path: "images/missing.png" } };
  await expect(call("edit_deck", { baseVersion: 0, title: "画像", edits: [image, unread] })).rejects.toThrow("not found");
  expect([staged.size, session.editor.deck.assets.length]).toEqual([0, 0]);
  await call("edit_deck", { baseVersion: 0, title: "画像", edits: [image] });
  expect([staged.size, session.editor.deck.assets.length]).toEqual([0, 1]);
});

it("names the edit that the agent sent in an error of a call that also reads an image", async () => {
  const { call } = setup();
  const image = {
    type: "addContent",
    slideId: "s1",
    content: { type: "image", id: "pic", path: "images/photo.png", x: 0, y: 0, width: 100, height: 50 },
  };
  // 適用時の誤り（indexと文言）。
  const applied = await failure(
    call("edit_deck", { baseVersion: 0, title: "画像", edits: [image, { type: "deleteElement", elementId: "missing" }] }),
  );
  expect(applied).toMatchObject({ index: 1, error: expect.stringMatching(/^Cannot apply edits\[1\]/u) });
  // 入力の形の誤り（diagnosticsのpath）。
  const invalid = await failure(
    call("edit_deck", { baseVersion: 0, title: "画像", edits: [image, { type: "moveBy", elementIds: ["pic"], dx: "右へ", dy: 0 }] }),
  );
  const paths = (invalid.diagnostics as { path: unknown[] }[]).map((d) => d.path.slice(0, 2));
  expect(paths.length).toBeGreaterThan(0);
  expect(paths).toEqual(paths.map(() => ["edits", 1]));
});

it("speaks of the image in an error of insert_image, which takes no edits", async () => {
  const { call } = setup();
  await call("edit_deck", {
    baseVersion: 0,
    title: "見出し",
    edits: [{ type: "addTextBox", slideId: "s1", id: "taken", rect: { x: 10, y: 10, width: 200, height: 40 }, text: "見出し" }],
  });
  const body = await failure(
    call("insert_image", { baseVersion: 1, slideId: "s1", path: "images/photo.png", title: "Photo", id: "taken" }),
  );
  expect(body.index).toBeUndefined();
  expect(body.error).toMatch(/^Cannot apply the image: /u);
});

it("tells insert_image of a slide that the person deleted since the read as a conflict, and of a slide that never was", async () => {
  const { session, staged, call } = setup();
  await call("read_deck");
  await session.apply([{ type: "deleteSlide", slideId: "s2" }], 0);
  const insert = (args: object) =>
    failure(call("insert_image", { baseVersion: 0, slideId: "s2", path: "images/photo.png", title: "Photo", ...args }));
  expect(await insert({})).toMatchObject({
    code: "edit-conflict",
    conflicts: [{ code: "target-deleted", target: "slide:s2" }],
    version: 1,
  });
  expect(await insert({ slideId: "missing" })).toMatchObject({ code: "not-found" });
  // The error of a wrong value names the field of insert_image, not of the edit that the host makes of it.
  for (const [args, path] of [
    [{ slideId: "no ID" }, ["slideId"]],
    [{ changeId: "no ID" }, ["changeId"]],
    [{ frame: { x: 0, y: 0, width: 0.001, height: 10 } }, ["frame", "width"]],
  ] as const)
    expect(await insert(args)).toMatchObject({ code: "invalid-input", diagnostics: [{ path }] });
  expect(staged.size).toBe(0);
});

it("fits an image into the frame that insert_image receives, as its definition describes", async () => {
  const { tools } = hostToolDefinitions(reference);
  const definition = tools.find((t) => t.name === "insert_image")!;
  const properties = definition.inputSchema.properties as Record<string, { description?: string }>;
  expect(definition.description).toMatch(/frame is a box in points that the image fits in proportionally/u);
  expect(definition.description).toMatch(/both width and height to updateContent/u);
  expect(properties.frame?.description).toMatch(/keeps its proportions/u);
  expect(properties.mode?.description).toMatch(/cover center-crops/u);
  // The 200 x 100 px image in a 300 pt square.
  const frame = { x: 0, y: 0, width: 300, height: 300 };
  const placed = async (args: Record<string, unknown>) => {
    const { session, call } = setup();
    await call("insert_image", { baseVersion: 0, slideId: "s1", path: "images/photo.png", title: "Photo", id: "pic", frame, ...args });
    const image = session.editor.deck.slides[0]!.elements.find((el) => el.id === "pic");
    if (image?.type !== "image") throw new Error("Expected the placed image.");
    return { image, session, call };
  };
  const contain = await placed({});
  expect(contain.image.frame).toMatchObject({ x: 0, y: points(75), cx: points(300), cy: points(150) });
  expect(contain.image.crop).toEqual({ left: 0, top: 0, right: 0, bottom: 0 });
  const cover = await placed({ mode: "cover" });
  expect(cover.image.frame).toMatchObject({ x: 0, y: 0, cx: points(300), cy: points(300) });
  expect(cover.image.crop).toEqual({ left: 25000, top: 0, right: 25000, bottom: 0 });
  // updateContent keeps the proportions when given one dimension, and sets both when given both.
  await contain.call("edit_deck", {
    baseVersion: 1,
    title: "Square image",
    edits: [{ type: "updateContent", elementId: "pic", y: 0, height: 300 }],
  });
  const resized = () => contain.session.editor.deck.slides[0]!.elements.find((el) => el.id === "pic")!.frame;
  expect(resized()).toMatchObject({ y: 0, cx: points(600), cy: points(300) });
  await contain.call("edit_deck", {
    baseVersion: 2,
    title: "Square image",
    edits: [{ type: "updateContent", elementId: "pic", width: 300, height: 300 }],
  });
  expect(resized()).toMatchObject({ y: 0, cx: points(300), cy: points(300) });
});

it("ホストのツールは、公開した定義どおりの入力だけを受け付ける", async () => {
  const { call, workspace } = setup();
  const ajv = new Ajv2020({ strict: false });
  const definitions = new Map(hostToolDefinitions(reference).tools.map((t) => [t.name, ajv.compile(t.inputSchema)]));
  // 定義の境界の内側と外側。document以外の引数で、型・範囲・未定義のプロパティ・重複を含める。
  const cases: [string, Record<string, unknown>][] = [
    ["list_documents", {}],
    ["list_documents", { extra: true }],
    ["create_document", { path: "slides/a.ptica" }],
    ["create_document", { path: "slides/a.ptica", template: "empty" }],
    ["create_document", { path: "slides/a.ptica", template: "blank" }],
    ["create_document", {}],
    ["open_document", { document: DOCUMENT }],
    ["open_document", { document: 1 }],
    ["list_fonts", { document: DOCUMENT, families: ["Meiryo"] }],
    ["list_fonts", { document: DOCUMENT, families: [" "] }],
    ["list_fonts", { document: DOCUMENT, families: Array.from({ length: 101 }, (_, i) => `f${i}`) }],
    ["render_slide", { document: DOCUMENT, slideId: "s1", width: 64 }],
    ["render_slide", { document: DOCUMENT, slideId: "s1", width: 63 }],
    ["render_slide", { document: DOCUMENT, slideIds: ["s1", "s1"] }],
    ["render_slide", { document: DOCUMENT, slideIds: [] }],
    ["render_slide", { document: DOCUMENT, version: -1 }],
    ["inspect_slide", { document: DOCUMENT, slideId: "s1" }],
    ["inspect_slide", { document: DOCUMENT, slideId: "s1", width: 640 }],
    ["insert_image", { document: DOCUMENT, baseVersion: 0, slideId: "s1", path: "images/photo.png", title: "Photo" }],
    ["insert_image", { document: DOCUMENT, baseVersion: 0, slideId: "s1", path: " ", title: "Photo" }],
    ["insert_image", { document: DOCUMENT, baseVersion: 0, slideId: "s1", path: "images/photo.png" }],
    ["insert_image", { document: DOCUMENT, baseVersion: 0, slideId: "s1", path: "images/photo.png", title: " " }],
    ["insert_image", { document: DOCUMENT, baseVersion: 0, slideId: "s1", path: "images/photo.png", title: "Photo", mode: "stretch" }],
    [
      "insert_image",
      { document: DOCUMENT, baseVersion: 0, slideId: "s1", path: "images/photo.png", title: "Photo", frame: { x: 0, y: 0, width: 10 } },
    ],
    [
      "insert_image",
      {
        document: DOCUMENT,
        baseVersion: 0,
        slideId: "s1",
        path: "images/photo.png",
        title: "Photo",
        crop: { x: -1, y: 0, width: 1, height: 1 },
      },
    ],
  ];
  for (const [name, args] of cases) {
    const published = definitions.get(name)!(args);
    const body = await callHostTool(workspace, name, args).then(() => undefined, toolErrorBody);
    const rejected = body?.code === "invalid-input";
    expect(rejected, `${name} ${JSON.stringify(args)}: ${JSON.stringify(body)}`).toBe(!published);
    if (rejected) expect(body!.diagnostics, name).toEqual(expect.arrayContaining([expect.objectContaining({ path: expect.any(Array) })]));
  }
  // 定義では表せない条件（slideIdとslideIdsの同時指定）は、同じ誤りの種類で返す。
  expect(await failure(call("render_slide", { slideId: "s1", slideIds: ["s2"] }))).toMatchObject({ code: "invalid-input" });
});

it("gives changes IDs that are unique across documents, and does not find a change of another one", async () => {
  let sequence = 0;
  const changeId = () => `c${++sequence}`;
  const [a, b] = [setup({ changeId }), setup({ changeId })];
  const notes = (text: string) => ({ baseVersion: 0, title: text, edits: [{ type: "setSpeakerNotes", slideId: "s1", text }] });
  expect(await a.call("edit_deck", notes("a"))).toMatchObject({ changeId: "c1" });
  expect(await b.call("edit_deck", notes("b"))).toMatchObject({ changeId: "c2" });
  expect(await failure(a.call("revert_change", { changeId: "c2" }))).toMatchObject({ code: "change-unknown" });
});

function nonEnglishDescriptions(value: unknown): string[] {
  if (!value || typeof value !== "object") return [];
  return Object.entries(value).flatMap(([key, child]) => {
    if (key === "description" && typeof child === "string") {
      return /[\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Han}]/u.test(child) ? [child] : [];
    }
    return nonEnglishDescriptions(child);
  });
}

describe("public MCP documentation", () => {
  const { call } = setup();
  const catalog = toolValue<{
    edits: { type: string }[];
    creatable: { extension: string }[];
    commands: { arguments: { command: string } }[];
  }>(reference.execute("get_edit_schema", {}));
  it("uses English for tool and catalog descriptions", () => {
    expect(nonEnglishDescriptions(hostToolDefinitions(reference))).toEqual([]);
    expect(nonEnglishDescriptions(catalog)).toEqual([]);
  });
  const lookups = [
    ...catalog.edits.map(({ type }) => ({ name: type, args: { type } })),
    ...catalog.creatable.map(({ extension }) => ({ name: extension, args: { extension } })),
    ...catalog.commands.map(({ arguments: args }) => ({ name: args.command, args })),
  ];
  it.each(lookups)("documents $name in English", async ({ args }) => {
    expect(nonEnglishDescriptions(await call("get_edit_schema", args))).toEqual([]);
  });
});

it("preserves user text in an edit", async () => {
  const { call } = setup();
  const text = "明日の発表";
  await call("edit_deck", { baseVersion: 0, title: text, edits: [{ type: "setSpeakerNotes", slideId: "s1", text }] });
  expect(JSON.stringify(await call("read_deck", { slideId: "s1" }))).toContain(text);
  expect(await call("read_deck")).toMatchObject({ changes: [{ title: text }] });
});
