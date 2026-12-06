// The definitions and calls of the tools that a host offers to AI over MCP. The VS Code extension and the headless page
// of the evaluation use this same layer, so the evaluation measures the interface that ships: the definitions, the
// checks of input, the targets of proposals and the shape of errors.
// The host implements listing, rendering, measuring and importing images as HostWorkspace and HostDocument. This layer
// uses no API of VS Code, of Node.js or of the DOM.
import type { Deck, Editor, Operation, Proposal, SlideIssue } from "@ptica/extension-office/model";
import { type DeckTools, type LayoutCommand, withEditSuggestions } from "@ptica/llm-tools";
import { type Static, type TSchema, Type } from "typebox";
import { type ImportedImage, imagePaths, originalEditPositions, withImportedImages } from "./image-paths.ts";
import { imageProposalFrame, imageProposalInput, ProposeImageInput, proposeImageTool } from "./image-proposal.ts";
import { ToolError, toolError, toolResultError } from "./tool-error.ts";
import { checkInput, publicSchema } from "./tool-input.ts";
import { layoutDeck, viewDeck } from "./view-data.ts";

// Node.js and browsers both have the Web Crypto API. The package compiles without the DOM types, so only the method
// that it uses is declared.
declare const crypto: { randomUUID(): string };

export const MAX_BATCH_SLIDES = 30;

/** 開いている1文書。ホストは呼び出しの前に画面の入力を確定し、文書の同期を確かめてから返す。 */
export interface HostDocument {
  readonly editor: Editor;
  readonly tools: DeckTools;
  /** 現在の版へ載せ直した未承認の提案（計測前）。使えなければ理由をToolErrorで投げる。 */
  proposal(id: string): Proposal;
  /** 現在の版へ載せ直し、文字量に合わせて計測した提案。 */
  prepareProposal(id: string): Promise<Proposal>;
  inspect(deck: Deck, slideId: string, version: number): Promise<{ issues: SlideIssue[] } & Record<string, unknown>>;
  render(deck: Deck, slideId: string, version: number, width: number): Promise<{ mimeType: string; data: string }>;
  listFonts(families: string[] | undefined): Promise<unknown>;
  /** 配置の命令を計測して展開する。取り込んだ画像は承認まで保持し、破棄に使うIDを返す。 */
  layout(deck: Deck, command: LayoutCommand): Promise<{ operations: Operation[]; staged: string[] }>;
  /** ワークスペースの画像を読み、承認まで文書の外に置く。 */
  stageImage(path: string, baseVersion: number): Promise<ImportedImage>;
  releaseImage(id: string): void;
  /** 提案ができたことを利用者の画面へ知らせる。 */
  proposed(proposalId: string): Promise<void>;
}

export interface HostWorkspace {
  /** 文書を指定しない操作の説明（get_edit_schema）に使う、作成できる拡張を登録した道具。 */
  readonly reference: DeckTools;
  listDocuments(): Promise<unknown>;
  createDocument(input: { path: string; workspace?: string; template: "standard" | "empty" }): Promise<unknown>;
  openDocument(document: string): Promise<unknown>;
  /** 開いている文書。開いていなければ document-not-open の誤りにする。 */
  document(uri: string): Promise<HostDocument>;
  /** 提案IDを持つ文書のURI。どの文書にもなければundefined。提案IDは文書をまたいで一意に振る。 */
  proposalDocument(id: string): string | undefined;
}

export type McpToolDefinition = { name: string; description: string; inputSchema: Record<string, unknown> };

const DocumentUri = Type.String({ description: "Document URI from list_documents" });
const SlideView = (render: boolean) =>
  Type.Object(
    {
      document: DocumentUri,
      slideId: Type.Optional(Type.String()),
      slideIds: Type.Optional(Type.Array(Type.String(), { minItems: 1, maxItems: MAX_BATCH_SLIDES, uniqueItems: true })),
      proposalId: Type.Optional(Type.String()),
      version: Type.Optional(Type.Integer({ minimum: 0, description: "Expected document version returned by read_deck or propose_edits" })),
      ...(render ? { width: Type.Optional(Type.Integer({ minimum: 64, maximum: 2048 })) } : {}),
    },
    { additionalProperties: false },
  );
const viewDescription = (render: boolean) =>
  `${
    render
      ? "Return a slide PNG and inspection issues from the same version. Use proposalId to preview edits. Superseded proposals follow the latest replacement, and accepted proposals show the document immediately after acceptance."
      : "Inspect slide bounds, text overflow, overlapping lines within a text frame, and stretched images. Dimensions and overflow use points. proposalId also works after acceptance. Pass suggestions[].edit directly to propose_edits when present."
  } Use slideId for one slide, slideIds for several, or omit both to ${
    render ? "render" : "inspect"
  } all slides (up to ${MAX_BATCH_SLIDES}) at the same version. Supply version to reject a stale request.`;

/** ホストが実装するツール。inputは公開する定義と実行時の検査の両方に使い、messageは入力が不正なときの文言。 */
const HOST_TOOLS = {
  propose_image: {
    description: proposeImageTool.description,
    input: ProposeImageInput,
    message: "Supply baseVersion, slideId, path, and valid image insertion options.",
  },
  list_documents: {
    description:
      "List workspace slide documents, including closed files. Use the document URI for edits. Call open_document for a closed file.",
    input: Type.Object({}, { additionalProperties: false }),
    message: "list_documents takes no arguments.",
  },
  create_document: {
    description:
      "Create and open a .ptica slide document at a new workspace path, e.g. slides/report.ptica. Use propose_edits to change its content.",
    input: Type.Object(
      {
        path: Type.String(),
        workspace: Type.Optional(Type.String({ description: "Workspace URI from list_documents.workspaces for multi-root workspaces" })),
        template: Type.Optional(
          Type.Enum(["standard", "empty"], {
            description:
              "standard (default) creates a master, six layouts, and a blank slide. empty creates a deck without masters, layouts, or slides for custom templates.",
          }),
        ),
      },
      { additionalProperties: false },
    ),
    message: "Supply path and optionally workspace and template (standard or empty).",
  },
  open_document: {
    description: "Open an existing document by URI from list_documents and preserve unsaved changes.",
    input: Type.Object({ document: DocumentUri }, { additionalProperties: false }),
    message: "Supply document.",
  },
  list_fonts: {
    description:
      "List editor-supported fonts and check availability on the display device. Choose status=available. supported=false indicates a name outside the catalog. Glyph coverage varies by font.",
    input: Type.Object(
      {
        document: DocumentUri,
        families: Type.Optional(Type.Array(Type.String({ minLength: 1, maxLength: 200, pattern: "\\S" }), { maxItems: 100 })),
      },
      { additionalProperties: false },
    ),
    message: "Supply up to 100 font family names of at most 200 characters each.",
  },
  inspect_slide: {
    description: viewDescription(false),
    input: SlideView(false),
    message: "Use slideId for one slide or slideIds for distinct slide IDs. See diagnostics for the input location.",
  },
  render_slide: {
    description: viewDescription(true),
    input: SlideView(true),
    message:
      "Use slideId for one slide or slideIds for distinct slide IDs. Render width must be 64–2048. See diagnostics for the input location.",
  },
} satisfies Record<string, { description: string; input: TSchema; message: string }>;
type HostToolName = keyof typeof HOST_TOOLS;
const isHostTool = (name: string): name is HostToolName => Object.hasOwn(HOST_TOOLS, name);

export function hostToolDefinitions(reference: DeckTools): { tools: McpToolDefinition[] } {
  return {
    tools: [
      ...Object.entries(HOST_TOOLS).map(([name, tool]) => ({ name, description: tool.description, inputSchema: publicSchema(tool.input) })),
      ...reference.definitions.map((t) => ({
        name: t.name,
        description: t.description,
        inputSchema:
          t.name === "get_edit_schema"
            ? t.input_schema
            : {
                ...t.input_schema,
                properties: { ...(t.input_schema.properties as object), document: publicSchema(DocumentUri) },
                required: [...((t.input_schema.required as string[] | undefined) ?? []), "document"],
              },
      })),
    ],
  };
}

const invalid = (message: string) => toolError("invalid-input", message);

/** ツールを呼ぶ。誤りはToolError（{error, code, ...}）で投げる。 */
export async function callHostTool(workspace: HostWorkspace, name: string, args: unknown): Promise<unknown> {
  if (name === "get_edit_schema") {
    const result = workspace.reference.execute(name, args);
    if (result.isError) throw toolResultError(result.content);
    return JSON.parse(result.content);
  }
  // ホストのツールは公開した定義と同じスキーマで検査する。llm-toolsの操作の引数はllm-toolsが検査する。
  if (isHostTool(name)) checkInput(HOST_TOOLS[name].input, args ?? {}, HOST_TOOLS[name].message);
  if (name === "list_documents") return workspace.listDocuments();
  if (name === "create_document") {
    const input = args as Static<(typeof HOST_TOOLS)["create_document"]["input"]>;
    return workspace.createDocument({
      path: input.path,
      ...(input.workspace !== undefined ? { workspace: input.workspace } : {}),
      template: input.template ?? "standard",
    });
  }
  if (name === "open_document") return workspace.openDocument((args as { document: string }).document);
  if (!args || typeof args !== "object" || !("document" in args) || typeof args.document !== "string")
    throw invalid("Specify the target document.");
  const host = await workspace.document(args.document);
  const { document: _, ...input } = args as Record<string, unknown>;
  try {
    if (name === "list_fonts") return await host.listFonts((input as { families?: string[] }).families);
    if (name === "render_slide" || name === "inspect_slide") return await viewSlides(host, name, input);
    return await propose(host, name, input);
  } catch (error) {
    throw otherDocumentProposal(workspace, args.document, input.proposalId, error);
  }
}

/** 別の文書の提案IDを渡したときは、提案がないとだけ返さず、その提案のある文書を示す。 */
function otherDocumentProposal(workspace: HostWorkspace, document: string, proposalId: unknown, error: unknown): unknown {
  if (typeof proposalId !== "string" || !(error instanceof ToolError) || error.body.code !== "proposal-unknown") return error;
  const owner = workspace.proposalDocument(proposalId);
  if (owner === undefined || owner === document) return error;
  return toolError("proposal-other-document", `Proposal ${proposalId} belongs to another document. Set document to ${owner}.`, {
    document: owner,
    proposalId,
  });
}

const proposalError = (host: HostDocument, id: string) => toolResultError(host.tools.proposalError(id).content);

async function viewSlides(host: HostDocument, name: "render_slide" | "inspect_slide", input: Record<string, unknown>) {
  const params = slideViewInput(input as SlideViewParams);
  const { editor, tools } = host;
  let deck = editor.deck;
  // 部分修正と同時なら置き換え先の提案を、ユーザーが先に承認していれば承認した直後の文書を対象にする。
  // 承認とAIの確認が前後しても、提案IDで同じ内容を確かめられる。
  const target = params.proposalId === undefined ? undefined : tools.proposalTarget(params.proposalId);
  if (target && "isError" in target) throw toolResultError(target.content);
  const proposalId = target?.proposalId;
  const version = target?.status === "accepted" ? target.version : editor.version;
  if (params.version !== undefined && params.version !== version)
    throw toolError(
      "stale-version",
      target?.status === "accepted"
        ? // 承認済みの提案は承認時点の版で照合する。read_deckの版（現在の版）と違うことを示す。
          `Proposal ${target.proposalId} was accepted at version ${version}. Omit version or specify ${version} to inspect it. The live document is at version ${editor.version}.`
        : `Expected version ${params.version}, found ${version}. Read the latest version with read_deck.`,
      { version, ...(target?.status === "accepted" ? { latestVersion: editor.version } : {}) },
    );
  if (target?.status === "accepted") {
    deck = target.deck;
  } else {
    if (proposalId !== undefined) {
      const proposal = await host.prepareProposal(proposalId);
      if (!proposal.preview || proposal.version !== editor.version) throw proposalError(host, proposalId);
      deck = proposal.preview;
    }
    if (editor.version !== version) throw toolError("stale-measurement", "The document changed during measurement. Request it again.");
  }
  const ids = params.slideIds ?? deck.slides.map((s) => s.id).slice(0, MAX_BATCH_SLIDES);
  const missing = ids.filter((id) => !deck.slides.some((s) => s.id === id));
  if (missing.length) throw toolError("not-found", `Slides not found: ${missing.join(", ")}`, { slideIds: missing });
  if (!params.slideIds && deck.slides.length > MAX_BATCH_SLIDES)
    throw toolError(
      "too-many-slides",
      `More than ${MAX_BATCH_SLIDES} slides requested. Split the request with slideIds (version ${version}).`,
      {
        version,
      },
    );
  // 全スライドを同じ版の文書から描画する。途中で文書が変わっても、結果の版は揃える。
  const results: Record<string, unknown>[] = [];
  for (const slideId of ids) {
    const view = viewDeck(deck, [deck.slides.find((s) => s.id === slideId)!]);
    // 描画には同じ版の検査結果を添える。検査が通っても見た目が崩れる・その逆を一度に確かめられる。
    const inspected = await host.inspect(view, slideId, version);
    const issues = withEditSuggestions(deck, slideId, inspected.issues);
    results.push(
      name === "inspect_slide"
        ? { slideId, version, ...inspected, issues }
        : { slideId, version, ...(await host.render(view, slideId, version, params.width ?? 1280)), issues },
    );
  }
  const latest = editor.version;
  const meta = {
    version,
    ...(proposalId ? { proposalId } : {}),
    ...(target?.status === "accepted" ? { status: "accepted", nextBaseVersion: editor.version } : {}),
    ...(proposalId !== params.proposalId ? { followedFrom: params.proposalId } : {}),
    ...(latest !== version ? { latestVersion: latest } : {}),
  };
  if (params.single) return { ...results[0], ...meta };
  return { ...meta, slides: results.map(({ version: _, ...rest }) => rest) };
}

/** render_slide・inspect_slideの入力（スキーマで検査済み）。slideIdは1枚（従来の形の結果）、slideIdsまたは省略は複数枚。 */
type SlideViewParams = { slideId?: string; slideIds?: string[]; proposalId?: string; version?: number; width?: number };
function slideViewInput(params: SlideViewParams) {
  // どちらか一方だけという条件はスキーマで表すと定義が読みにくくなるので、ここで検査する。
  if (params.slideId !== undefined && params.slideIds !== undefined) throw invalid("Specify either slideId or slideIds.");
  return {
    single: params.slideId !== undefined,
    ...(params.slideId !== undefined ? { slideIds: [params.slideId] } : params.slideIds ? { slideIds: params.slideIds } : {}),
    ...(params.proposalId !== undefined ? { proposalId: params.proposalId } : {}),
    ...(params.version !== undefined ? { version: params.version } : {}),
    ...(params.width !== undefined ? { width: params.width } : {}),
  };
}

/** 提案中の未承認の文書。置き換え・失効していればその理由の誤りにする。 */
function proposalDeck(host: HostDocument, proposalId: string | undefined): Deck {
  if (proposalId === undefined) return host.editor.deck;
  const preview = host.proposal(proposalId).preview;
  if (!preview) throw proposalError(host, proposalId);
  return preview;
}

async function propose(host: HostDocument, toolName: string, args: Record<string, unknown>) {
  let name = toolName;
  let input: unknown = args;
  const staged: string[] = [];
  const release = () => {
    for (const id of staged) host.releaseImage(id);
  };
  let importedImage: { assetId: string; elementId: string } | undefined;
  let value: { proposalId: string } & Record<string, unknown>;
  // pathの画像を取り込むと登録の編集を先頭に足し、propose_imageは編集の列をすべて組み立てる。
  // 誤りの位置はAIが送った編集の番号へ戻し、ホストが足した編集の誤りはその名前で示す。
  let hostEdits: { count: number; name?: (index: number) => string } = { count: 0 };
  try {
    if (name === "propose_image") {
      const params = imageProposalInput(input);
      if (params.baseVersion !== host.editor.version)
        throw toolError("stale-base", "The document changed. Read the latest version with read_deck.", { version: host.editor.version });
      const deck = proposalDeck(host, params.proposalId);
      if (!deck.slides.some((slide) => slide.id === params.slideId))
        throw toolError("not-found", "Target slide not found.", { slideId: params.slideId });
      const elementId = params.id ?? `picture-${crypto.randomUUID()}`;
      const { raster: asset, vector } = await host.stageImage(params.path, params.baseVersion);
      staged.push(asset.id);
      if (vector) staged.push(vector.id);
      const assetId = asset.id;
      importedImage = { assetId, elementId };
      const size = params.crop ? { pixelWidth: params.crop.width, pixelHeight: params.crop.height } : (vector ?? asset);
      const frame = imageProposalFrame(deck, size, params.frame);
      input = {
        baseVersion: params.baseVersion,
        label: params.label ?? "Insert image",
        ...(params.proposalId ? { proposalId: params.proposalId } : {}),
        edits: [
          { type: "insertAsset", index: deck.assets.length, asset },
          ...(vector ? [{ type: "insertAsset", index: deck.assets.length + 1, asset: vector }] : []),
          params.crop || vector
            ? {
                type: "addContent",
                slideId: params.slideId,
                content: {
                  type: "image",
                  id: elementId,
                  assetId,
                  ...(vector ? { vectorAssetId: vector.id } : {}),
                  ...(params.crop ? { crop: params.crop } : { mode: params.mode ?? "contain" }),
                  x: frame.x / 12700,
                  y: frame.y / 12700,
                  width: frame.cx / 12700,
                  height: frame.cy / 12700,
                },
              }
            : {
                type: "addImage",
                slideId: params.slideId,
                id: elementId,
                assetId,
                rect: { x: frame.x / 12700, y: frame.y / 12700, width: frame.cx / 12700, height: frame.cy / 12700 },
                mode: params.mode ?? "contain",
              },
        ],
      };
      // AIは編集の列を送っていないので、組み立てた編集の誤りは番号ではなく登録・配置として示す。
      const assetEdits = vector ? 2 : 1;
      hostEdits = { count: assetEdits + 1, name: (index) => (index < assetEdits ? "Register image" : "Place image") };
      name = "propose_edits";
    }
    // 画像の内容のpathはここで取り込み、取り込み・配置・削除を一つの編集案にする（途中の状態を承認させない）。
    if (name === "propose_edits" && input && typeof input === "object" && Array.isArray((input as { edits?: unknown }).edits)) {
      const request = input as { baseVersion: number; proposalId?: string; edits: unknown[] };
      const paths = imagePaths(request.edits);
      if (paths.length) {
        const base = proposalDeck(host, request.proposalId);
        const assets = new Map<string, ImportedImage>();
        for (const path of paths) {
          const asset = await host.stageImage(path, request.baseVersion);
          staged.push(asset.raster.id);
          if (asset.vector) staged.push(asset.vector.id);
          assets.set(path, asset);
        }
        const edits = withImportedImages(request.edits, assets, base.assets.length);
        hostEdits = { count: edits.length - request.edits.length };
        input = { ...request, edits };
      }
    }
    const result = await host.tools.executeAsync(
      name,
      input,
      async (deck, command) => {
        const layout = await host.layout(layoutDeck(deck, command), command);
        staged.push(...layout.staged);
        // 新規配置では既存本文を転送せず、再配置では対象ページだけを送る。挿入位置はホストで解決する。
        return layout.operations.map((op) =>
          op.type === "insertSlide" && command.type === "composeSlide"
            ? { ...op, index: command.index ?? deck.slides.length }
            : op.type === "insertElement" && command.type === "addContent"
              ? { ...op, index: deck.slides.find((s) => s.id === op.slideId)?.elements.length ?? 0 }
              : op,
        );
      },
      (id) => host.prepareProposal(id),
    );
    if (result.isError) {
      const error = toolResultError(result.content);
      throw new ToolError(originalEditPositions(error.body, hostEdits.count, hostEdits.name));
    }
    value = JSON.parse(result.content);
  } catch (error) {
    release();
    throw error;
  }
  // 提案はできているので、画面への通知に失敗しても取り込んだ画像は破棄しない。
  if (name === "propose_edits" || name === "propose_extension") await host.proposed(value.proposalId);
  return importedImage ? { ...value, ...importedImage } : value;
}
