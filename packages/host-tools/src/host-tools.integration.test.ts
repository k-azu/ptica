import { officeExtension } from "@ptica/extension-office";
import type { ExtensionRegistry } from "@ptica/extension-office/app-api";
import { Editor } from "@ptica/extension-office/app-api";
// MCPの共通層を、描画・計測を置き換えたホストと実際の文書セッションで通す。
// VSCodeの拡張ホストと評価の頭なしページは同じ層を使うので、ここで公開定義と誤りの形を固定する。
import { createEmptyDeck, createSlide, points, type Section } from "@ptica/extension-office/model";
import { createDeckTools } from "@ptica/llm-tools";
import { createSlideSdk } from "@ptica/sdk";
import { Ajv2020 } from "ajv/dist/2020.js";
import { describe, expect, it, vi } from "vitest";
import { toolValue } from "../../../tests/fixtures/tool-results.ts";
import { TOOL_ERRORS } from "./error-codes.ts";
import { callHostTool, type HostDocument, type HostWorkspace, hostToolDefinitions } from "./host-tools.ts";
import { DocumentSession } from "./session.ts";
import { ToolError, toolErrorBody } from "./tool-error.ts";

const sdk = createSlideSdk(officeExtension);

const DOCUMENT = "file:///workspace/deck.ptica";
// 文書を指定しない操作の説明に使う道具。状態を持たないので全テストで共有する。
const reference = createDeckTools(new Editor(createEmptyDeck(), { extensions: sdk.extensions as unknown as ExtensionRegistry }));

function setup(
  options: {
    proposed?: (proposalId: string, replaced?: string) => Promise<void>;
    proposalId?: () => string;
    uri?: string;
    sections?: Section[];
  } = {},
) {
  const uri = options.uri ?? DOCUMENT;
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s1"), createSlide("s2"));
  if (options.sections) deck.sections = options.sections;
  const staged = new Set<string>();
  const session = new DocumentSession(sdk, deck, async () => true, {
    acceptAsset: (asset) => staged.has(asset.id),
    ...(options.proposalId ? { proposalId: options.proposalId } : {}),
  });
  const rendered: string[] = [];
  const host: HostDocument = {
    editor: session.editor,
    tools: session.tools,
    proposal: (id) => session.proposal(id),
    prepareProposal: (id) => session.prepareProposal(id),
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
    proposed: options.proposed ?? (async () => {}),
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
    proposalDocument: (id) => (session.tools.proposalStatus(id).status === "unknown" ? undefined : uri),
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

it("文書の説明以外のツールは対象の文書を必須にし、ホストのツールとllm-toolsの操作を1つの一覧で公開する", () => {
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
      "propose_edits",
      "propose_extension",
      "propose_image",
      "read_deck",
      "render_slide",
      "withdraw_proposal",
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
  expect(await failure(call("render_slide", { slideId: "s1", proposalId: "p9" }))).toMatchObject({ code: expect.any(String) });
  expect(await failure(call("propose_image", { baseVersion: read.version + 1, slideId: "s1", path: "images/photo.png" }))).toMatchObject({
    code: "stale-base",
  });
});

it("提案の承認後も提案IDで承認直後の文書を同じ版で描画し、複数枚は同じ版から描画する", async () => {
  const { call, session, rendered } = setup();
  const { proposalId } = (await call("propose_edits", {
    baseVersion: 0,
    label: "見出し",
    edits: [{ type: "addTextBox", slideId: "s1", id: "t", rect: { x: 10, y: 10, width: 200, height: 40 }, text: "見出し" }],
  })) as { proposalId: string };
  await session.accept(proposalId);
  const accepted = (await call("render_slide", { slideId: "s1", proposalId })) as Record<string, unknown>;
  expect(accepted).toMatchObject({ status: "accepted", version: 1, nextBaseVersion: 1, proposalId, slideId: "s1", data: "AA==" });
  const all = (await call("render_slide", {})) as { version: number; slides: { slideId: string }[] };
  expect(all.version).toBe(1);
  expect(all.slides.map((s) => s.slideId)).toEqual(["s1", "s2"]);
  expect(rendered).toEqual(["s1@1", "s1@1", "s2@1"]);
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

it("propose_edits sends the layout host a valid document when the deck has sections", async () => {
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
  await call("propose_edits", { baseVersion: 0, label: "Reflow", edits: [{ type: "reflowSlide", slideId: "s2" }] });
  await call("propose_edits", {
    baseVersion: 0,
    label: "Text",
    edits: [{ type: "addContent", slideId: "s1", content: { type: "text", id: "t", text: "Title", width: 100 } }],
  });
  expect(sent).toEqual([["s2"], []]);
});

it("画像の提案に失敗したら取り込んだ画像を破棄し、提案後の画面通知の失敗では破棄しない", async () => {
  const failing = setup();
  expect(
    await failure(failing.call("propose_image", { baseVersion: 0, slideId: "s1", path: "images/photo.png", proposalId: "p404" })),
  ).toMatchObject({ code: expect.any(String) });
  expect(
    await failure(
      failing.call("propose_edits", {
        baseVersion: 0,
        label: "画像",
        edits: [
          {
            type: "addContent",
            slideId: "s1",
            content: { type: "image", id: "pic", path: "images/photo.png", x: 0, y: 0, width: 100, height: 50 },
          },
          { type: "deleteElement", elementId: "missing" },
        ],
      }),
    ),
  ).toMatchObject({ error: expect.stringContaining("missing") });
  expect(failing.staged.size).toBe(0);
});

it("画像のpathを取り込んでも、誤りの位置はAIが送った編集の番号で返す", async () => {
  const { call } = setup();
  const image = {
    type: "addContent",
    slideId: "s1",
    content: { type: "image", id: "pic", path: "images/photo.png", x: 0, y: 0, width: 100, height: 50 },
  };
  // 適用時の誤り（indexと文言）。
  const applied = await failure(
    call("propose_edits", { baseVersion: 0, label: "画像", edits: [image, { type: "deleteElement", elementId: "missing" }] }),
  );
  expect(applied).toMatchObject({ index: 1, error: expect.stringMatching(/^Cannot apply edits\[1\]/u) });
  // 入力の形の誤り（diagnosticsのpath）。
  const invalid = await failure(
    call("propose_edits", { baseVersion: 0, label: "画像", edits: [image, { type: "moveBy", elementIds: ["pic"], dx: "右へ", dy: 0 }] }),
  );
  const paths = (invalid.diagnostics as { path: unknown[] }[]).map((d) => d.path.slice(0, 2));
  expect(paths.length).toBeGreaterThan(0);
  expect(paths).toEqual(paths.map(() => ["edits", 1]));
});

it("registers the image of an alternative in that alternative alone", async () => {
  const { call, session, host } = setup();
  const placed: unknown[] = [];
  host.layout = async (_deck, command) => {
    placed.push(command);
    return { operations: [], staged: [] };
  };
  const image = (path: string) => ({
    type: "addContent",
    slideId: "s1",
    content: { type: "image", id: "pic", path, x: 0, y: 0, width: 100, height: 50 },
  });
  const { proposalId } = (await call("propose_edits", {
    baseVersion: 0,
    label: "A picture for the title",
    variants: [
      { label: "Photo", edits: [image("images/photo.png")] },
      { label: "Logo", edits: [image("images/logo.png")] },
    ],
  })) as { proposalId: string };
  // Each alternative places the image it imported, by its assetId.
  expect(placed).toMatchObject([{ content: { assetId: "image-1" } }, { content: { assetId: "image-2" } }]);
  expect(JSON.stringify(placed)).not.toContain("path");
  // It registers that image on its own, so the image of the alternative the user declines never reaches the document.
  const variants = session.tools.pending()[0]!.variants;
  expect(variants.map((variant) => variant.proposal.preview!.assets.map((asset) => asset.id))).toEqual([["image-1"], ["image-2"]]);
  await session.accept(proposalId, undefined, { variant: 1 });
  expect(session.editor.deck.assets.map((asset) => asset.id)).toEqual(["image-2"]);
  expect(session.tools.proposalStatus(proposalId)).toMatchObject({ status: "accepted", variant: "Logo" });
});

it("maps an error in an alternative back to the edit the AI sent in it", async () => {
  const { call } = setup();
  const image = {
    type: "addContent",
    slideId: "s1",
    content: { type: "image", id: "pic", path: "images/photo.png", x: 0, y: 0, width: 100, height: 50 },
  };
  const applied = await failure(
    call("propose_edits", {
      baseVersion: 0,
      label: "A picture for the title",
      variants: [{ label: "Photo", edits: [image, { type: "deleteElement", elementId: "missing" }] }],
    }),
  );
  expect(applied).toMatchObject({ index: 1, error: expect.stringMatching(/^Cannot apply variants\[0\]\.edits\[1\]/u) });
  const invalid = await failure(
    call("propose_edits", {
      baseVersion: 0,
      label: "A picture for the title",
      edits: [image],
      variants: [{ label: "Photo", edits: [{ type: "moveBy", elementIds: ["pic"], dx: "右へ", dy: 0 }] }],
    }),
  );
  expect((invalid.diagnostics as { path: unknown[] }[]).map((d) => d.path.slice(0, 4))).toEqual(
    (invalid.diagnostics as unknown[]).map(() => ["variants", 0, "edits", 0]),
  );
});

it("propose_imageの誤りは、AIが送っていない編集の番号ではなく画像の登録・配置の誤りとして返す", async () => {
  const { call } = setup();
  const { proposalId } = (await call("propose_edits", {
    baseVersion: 0,
    label: "見出し",
    edits: [{ type: "addTextBox", slideId: "s1", id: "taken", rect: { x: 10, y: 10, width: 200, height: 40 }, text: "見出し" }],
  })) as { proposalId: string };
  // 既存の提案にある要素と同じIDで配置すると、ホストが組んだ配置の編集が失敗する。
  const body = await failure(call("propose_image", { baseVersion: 0, slideId: "s1", path: "images/photo.png", id: "taken", proposalId }));
  expect(body.index).toBeUndefined();
  expect(body.error).not.toMatch(/edits\[\d+\]/u);
  expect(body.error).toMatch(/^Cannot apply Place image/u);
});

it("fits an image into the frame that propose_image receives, as its definition describes", async () => {
  const { tools } = hostToolDefinitions(reference);
  const definition = tools.find((t) => t.name === "propose_image")!;
  const properties = definition.inputSchema.properties as Record<string, { description?: string }>;
  expect(definition.description).toMatch(/frame is a box in points that the image fits in proportionally/u);
  expect(definition.description).toMatch(/both width and height to updateContent/u);
  expect(properties.frame?.description).toMatch(/keeps its proportions/u);
  expect(properties.mode?.description).toMatch(/cover center-crops/u);
  // The 200 x 100 px image in a 300 pt square.
  const frame = { x: 0, y: 0, width: 300, height: 300 };
  const placed = async (args: Record<string, unknown>) => {
    const { session, call } = setup();
    await call("propose_image", { baseVersion: 0, slideId: "s1", path: "images/photo.png", id: "pic", frame, ...args });
    const image = session.tools.pending()[0]!.proposal.preview!.slides[0]!.elements.find((el) => el.id === "pic");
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
  const proposalId = contain.session.tools.pending()[0]!.id;
  await contain.call("propose_edits", {
    baseVersion: 0,
    proposalId,
    label: "Square image",
    edits: [{ type: "updateContent", elementId: "pic", y: 0, height: 300 }],
  });
  const resized = () => contain.session.tools.pending()[0]!.proposal.preview!.slides[0]!.elements.find((el) => el.id === "pic")!.frame;
  expect(resized()).toMatchObject({ y: 0, cx: points(600), cy: points(300) });
  await contain.call("propose_edits", {
    baseVersion: 0,
    proposalId: contain.session.tools.pending()[0]!.id,
    label: "Square image",
    edits: [{ type: "updateContent", elementId: "pic", width: 300, height: 300 }],
  });
  expect(resized()).toMatchObject({ y: 0, cx: points(300), cy: points(300) });
});

it("画像の取り込み後に画面への通知が失敗しても、提案の画像は破棄しない", async () => {
  const notified = setup({
    proposed: async () => {
      throw new Error("画面へ送れません");
    },
  });
  await expect(notified.call("propose_image", { baseVersion: 0, slideId: "s1", path: "images/photo.png" })).rejects.toThrow(
    "画面へ送れません",
  );
  expect(notified.staged.size).toBe(1);
  expect(notified.session.tools.pending()).toHaveLength(1);
});

it("tells the view which proposal a revision replaces", async () => {
  const told: [string, string | undefined][] = [];
  const { call } = setup({
    proposed: async (proposalId, replaced) => {
      told.push([proposalId, replaced]);
    },
  });
  const notes = (text: string) => [{ type: "setSlideProps", slideId: "s1", props: { notes: text } }];
  const first = (await call("propose_edits", { baseVersion: 0, label: "First", edits: notes("a") })) as { proposalId: string };
  const second = (await call("propose_edits", { baseVersion: 0, proposalId: first.proposalId, label: "Second", edits: notes("b") })) as {
    proposalId: string;
  };
  expect(told).toEqual([
    [first.proposalId, undefined],
    [second.proposalId, first.proposalId],
  ]);
});

it("checks the input that reading images depends on before it reads them", async () => {
  const { call, host } = setup();
  const stageImage = vi.spyOn(host, "stageImage");
  const image = (content: Record<string, unknown> = {}) => ({
    type: "addContent",
    slideId: "s1",
    content: { type: "image", id: "pic", path: "images/photo.png", x: 0, y: 0, width: 100, height: 50, ...content },
  });
  const request = { baseVersion: 0, label: "Photo", edits: [image()] };
  for (const input of [
    // The host compares baseVersion with the document while reading, which would report a changed document instead.
    { ...request, baseVersion: -1 },
    { ...request, baseVersion: "0" },
    { baseVersion: 0, edits: [image()] },
    { ...request, proposalId: 1 },
    { ...request, edits: [image({ assetId: "image-1" })] },
  ])
    expect(await failure(call("propose_edits", input)), JSON.stringify(input)).toMatchObject({ code: "invalid-input" });
  expect(stageImage).not.toHaveBeenCalled();
  await expect(call("propose_edits", request)).resolves.toHaveProperty("proposalId");
  expect(stageImage).toHaveBeenCalledTimes(1);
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
    ["propose_image", { document: DOCUMENT, baseVersion: 0, slideId: "s1", path: "images/photo.png" }],
    ["propose_image", { document: DOCUMENT, baseVersion: 0, slideId: "s1", path: " " }],
    ["propose_image", { document: DOCUMENT, baseVersion: 0, slideId: "s1", path: "images/photo.png", mode: "stretch" }],
    ["propose_image", { document: DOCUMENT, baseVersion: 0, slideId: "s1", path: "images/photo.png", frame: { x: 0, y: 0, width: 10 } }],
    [
      "propose_image",
      { document: DOCUMENT, baseVersion: 0, slideId: "s1", path: "images/photo.png", crop: { x: -1, y: 0, width: 1, height: 1 } },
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

it("文書をまたいで一意な提案IDを使い、別の文書の提案IDには対象の文書を示す", async () => {
  let sequence = 0;
  const proposalId = () => `p${++sequence}`;
  const OTHER = "file:///workspace/other.ptica";
  const a = setup({ proposalId });
  const b = setup({ proposalId, uri: OTHER });
  const workspace: HostWorkspace = {
    ...a.workspace,
    document: async (uri) => (uri === DOCUMENT ? a.host : uri === OTHER ? b.host : a.workspace.document(uri)),
    proposalDocument: (id) => a.workspace.proposalDocument(id) ?? b.workspace.proposalDocument(id),
  };
  const edit = (id: string) => [{ type: "addTextBox", slideId: "s1", id, rect: { x: 10, y: 10, width: 200, height: 40 }, text: "見出し" }];
  const first = (await callHostTool(workspace, "propose_edits", { document: DOCUMENT, baseVersion: 0, label: "A", edits: edit("a") })) as {
    proposalId: string;
  };
  const second = (await callHostTool(workspace, "propose_edits", { document: OTHER, baseVersion: 0, label: "B", edits: edit("b") })) as {
    proposalId: string;
  };
  expect([first.proposalId, second.proposalId]).toEqual(["p1", "p2"]);
  // 文書を取り違えて別の文書の提案IDを渡すと、その提案のある文書を示す。
  for (const [name, args] of [
    ["render_slide", { slideId: "s1", proposalId: second.proposalId }],
    ["read_deck", { proposalId: second.proposalId }],
    ["propose_edits", { baseVersion: 0, label: "続き", proposalId: second.proposalId, edits: edit("c") }],
  ] as const)
    expect(await failure(callHostTool(workspace, name, { document: DOCUMENT, ...args }))).toMatchObject({
      code: "proposal-other-document",
      document: OTHER,
    });
  // どの文書にもないIDは、従来どおり提案がないことを返す。
  expect(await failure(callHostTool(workspace, "read_deck", { document: DOCUMENT, proposalId: "p99" }))).toMatchObject({
    code: "proposal-unknown",
  });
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

it("preserves user text in a proposed slide edit", async () => {
  const { call } = setup();
  const text = "明日の発表";
  const proposal = (await call("propose_edits", {
    baseVersion: 0,
    label: text,
    edits: [{ type: "setSpeakerNotes", slideId: "s1", text }],
  })) as { proposalId: string };
  const result = await call("read_deck", { proposalId: proposal.proposalId, slideId: "s1" });
  expect(JSON.stringify(result)).toContain(text);
});
