// The definitions and calls of the tools that a host offers to AI over MCP. The VS Code extension and the headless page
// of the evaluation use this same layer, so the evaluation measures the interface that ships: the definitions, the
// checks of input, the targets of proposals and the shape of errors.
// The host implements listing, rendering, measuring and importing images as HostWorkspace and HostDocument. This layer
// uses no API of VS Code, of Node.js or of the DOM.
import type { Editor } from "@ptica/core";
import type { Deck, Operation, Proposal, SlideIssue } from "@ptica/core/app-api";
import {
  DeckToolError,
  type DeckTools,
  type LayoutCommand,
  proposalMetadata,
  type ToolDefinition,
  type ToolOutcome,
  withEditSuggestions,
} from "@ptica/llm-tools";
import { type Static, type TSchema, Type } from "typebox";
import { type ImportedEdits, type ImportedImage, imagePaths, originalEditPositions, withImportedImages } from "./image-paths.ts";
import { type ImageProposalInput, imageProposalRect, ProposeImageInput } from "./image-proposal.ts";
import { ToolError, toolError } from "./tool-error.ts";
import { checkInput, publicSchema } from "./tool-input.ts";
import { uniqueId } from "./unique-id.ts";
import { layoutDeck, viewDeck } from "./view-data.ts";

export const MAX_BATCH_SLIDES = 30;

/** One open document. Before returning it, the host commits pending input on screen and makes sure the document is in sync. */
export interface HostDocument {
  readonly editor: Editor;
  readonly tools: DeckTools;
  /** The pending proposal rebased onto the current version, before measurement. Throws a ToolError with the reason when it cannot be used. */
  proposal(id: string): Proposal;
  /** The pending proposal rebased onto the current version and measured against its text. */
  prepareProposal(id: string): Promise<Proposal>;
  inspect(deck: Deck, slideId: string, version: number): Promise<{ issues: SlideIssue[] } & Record<string, unknown>>;
  render(deck: Deck, slideId: string, version: number, width: number): Promise<{ mimeType: string; data: string }>;
  listFonts(families: string[] | undefined): Promise<unknown>;
  /** Measures and expands a layout command. Keeps imported images until approval and returns the IDs used to discard them. */
  layout(deck: Deck, command: LayoutCommand): Promise<{ operations: Operation[]; staged: string[] }>;
  /** Reads a workspace image and keeps it outside the document until approval. */
  stageImage(path: string, baseVersion: number): Promise<ImportedImage>;
  releaseImage(id: string): void;
  /**
   * Tells the user on screen that a proposal is ready. replaced is the proposal it revises, if any, so that a view
   * showing that one can show the revision in its place.
   */
  proposed(proposalId: string, replaced?: string): Promise<void>;
}

export interface HostWorkspace {
  /** Tools with the creatable extensions registered, which describe operations without a document (get_edit_schema). */
  readonly reference: DeckTools;
  listDocuments(): Promise<unknown>;
  /** `path` comes from the agent. Resolve it inside the workspace and refuse any other path with invalid-input. */
  createDocument(input: { path: string; workspace?: string; template: "standard" | "empty" }): Promise<unknown>;
  openDocument(document: string): Promise<unknown>;
  /** The open document. Throws a document-not-open error when it is not open. */
  document(uri: string): Promise<HostDocument>;
  /** The URI of the document that holds the proposal ID, or undefined. Proposal IDs are unique across documents. */
  proposalDocument(id: string): string | undefined;
}

export type McpToolDefinition = { name: string; description: string; inputSchema: Record<string, unknown> };

const DocumentUri = Type.String({ description: "Document URI from list_documents" });
const slideView = {
  document: DocumentUri,
  slideId: Type.Optional(Type.String()),
  slideIds: Type.Optional(Type.Array(Type.String(), { minItems: 1, maxItems: MAX_BATCH_SLIDES, uniqueItems: true })),
  proposalId: Type.Optional(Type.String()),
  version: Type.Optional(Type.Integer({ minimum: 0, description: "Expected document version returned by read_deck or propose_edits" })),
};
const InspectSlideInput = Type.Object(slideView, { additionalProperties: false });
const RenderSlideInput = Type.Object(
  { ...slideView, width: Type.Optional(Type.Integer({ minimum: 64, maximum: 2048 })) },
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

/** A tool that the MCP server offers: its published definition and how it runs a call. */
interface HostTool {
  definition: McpToolDefinition;
  call(workspace: HostWorkspace, args: unknown): Promise<unknown>;
}
/**
 * A tool that the host implements. It checks the arguments against input, which is also the published definition,
 * before it looks up the document. message is the error for input that does not match.
 */
function hostTool<T extends TSchema>(
  name: string,
  tool: { description: string; input: T; message: string; run: (workspace: HostWorkspace, input: Static<T>) => Promise<unknown> },
): HostTool {
  const { description, input, message, run } = tool;
  return {
    definition: { name, description, inputSchema: publicSchema(input) },
    call: (workspace, args) => run(workspace, checkInput(input, args ?? {}, message)),
  };
}

const HOST_TOOLS: HostTool[] = [
  hostTool("propose_image", {
    description:
      "Propose inserting a workspace PNG, JPEG, GIF, or SVG. path is relative to the document workspace or absolute within it. Maximum 20 MiB. frame is a box in points that the image fits in proportionally: mode contain (default) centers the whole image in it, and cover crops the image to fill it. Without frame, the image is centered and scaled to fit 70% of the slide's width and height. crop selects a region in original pixels. To give the image other proportions, pass both width and height to updateContent for the placed image. Supply proposalId to revise a pending proposal. Files are saved on approval.",
    input: ProposeImageInput,
    message: "Supply baseVersion, slideId, path, and valid image insertion options.",
    run: (workspace, input) => inDocument(workspace, input, (host) => propose(host, { image: input })),
  }),
  hostTool("list_documents", {
    description:
      "List workspace slide documents, including closed files. Use the document URI for edits. Call open_document for a closed file.",
    input: Type.Object({}, { additionalProperties: false }),
    message: "list_documents takes no arguments.",
    run: (workspace) => workspace.listDocuments(),
  }),
  hostTool("create_document", {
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
    run: (workspace, input) =>
      workspace.createDocument({
        path: input.path,
        ...(input.workspace !== undefined ? { workspace: input.workspace } : {}),
        template: input.template ?? "standard",
      }),
  }),
  hostTool("open_document", {
    description: "Open an existing document by URI from list_documents and preserve unsaved changes.",
    input: Type.Object({ document: DocumentUri }, { additionalProperties: false }),
    message: "Supply document.",
    run: (workspace, input) => workspace.openDocument(input.document),
  }),
  hostTool("list_fonts", {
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
    run: (workspace, input) => inDocument(workspace, input, (host) => host.listFonts(input.families)),
  }),
  hostTool("inspect_slide", {
    description: viewDescription(false),
    input: InspectSlideInput,
    message: "Use slideId for one slide or slideIds for distinct slide IDs. See diagnostics for the input location.",
    run: (workspace, input) => inDocument(workspace, input, (host) => viewSlides(host, "inspect_slide", input)),
  }),
  hostTool("render_slide", {
    description: viewDescription(true),
    input: RenderSlideInput,
    message:
      "Use slideId for one slide or slideIds for distinct slide IDs. Render width must be 64–2048. See diagnostics for the input location.",
    run: (workspace, input) => inDocument(workspace, input, (host) => viewSlides(host, "render_slide", input)),
  }),
];

/**
 * A tool of llm-tools. get_edit_schema describes edits without a document, so it runs on the workspace's reference tools.
 * Every other tool runs on the open document that its document argument names.
 */
function deckTool({ name, description, input_schema }: ToolDefinition): HostTool {
  if (name === "get_edit_schema")
    return {
      definition: { name, description, inputSchema: input_schema },
      call: async (workspace, args) => resultOf(workspace.reference.run(name, args)),
    };
  const inputSchema = {
    ...input_schema,
    properties: { ...(input_schema.properties as object), document: publicSchema(DocumentUri) },
    required: [...((input_schema.required as string[] | undefined) ?? []), "document"],
  };
  return { definition: { name, description, inputSchema }, call: (workspace, args) => onDocument(workspace, name, args) };
}

/** Every tool that the server offers, in the order it lists them. */
const hostTools = (reference: DeckTools): HostTool[] => [...HOST_TOOLS, ...reference.definitions.map(deckTool)];

export function hostToolDefinitions(reference: DeckTools): { tools: McpToolDefinition[] } {
  return { tools: hostTools(reference).map((tool) => tool.definition) };
}

const invalid = (message: string) => toolError("invalid-input", message);

/** The error that the MCP layer throws for a call that a tool of llm-tools refused, with the same body. */
const hostError = ({ body }: DeckToolError) => new ToolError(body);

/** The value of a call that succeeded. A failed call throws its error. */
function resultOf(outcome: ToolOutcome): unknown {
  if (!outcome.ok) throw hostError(outcome.error);
  return outcome.value;
}

/** Calls a tool. Errors are thrown as ToolError ({error, code, ...}). */
export async function callHostTool(workspace: HostWorkspace, name: string, args: unknown): Promise<unknown> {
  const tools = hostTools(workspace.reference);
  const tool = tools.find((candidate) => candidate.definition.name === name);
  // A name that no tool has gets the names of every tool, before any check of the arguments.
  if (!tool) throw toolError("unknown-tool", `Unknown tool: ${name}`, { tools: tools.map((candidate) => candidate.definition.name) });
  return tool.call(workspace, args);
}

/** Runs a tool of llm-tools on the document that args names. llm-tools checks the other arguments. */
async function onDocument(workspace: HostWorkspace, name: string, args: unknown): Promise<unknown> {
  if (!args || typeof args !== "object" || !("document" in args) || typeof args.document !== "string")
    throw invalid("Specify the target document.");
  const { document, ...input } = args as Record<string, unknown> & { document: string };
  return inDocument(workspace, { document, proposalId: input.proposalId }, (host) => propose(host, { name, input }));
}

/** Runs a call on the open document. A proposal that the document lacks may belong to another one, which the error names. */
async function inDocument<T>(
  workspace: HostWorkspace,
  { document, proposalId }: { document: string; proposalId?: unknown },
  run: (host: HostDocument) => Promise<T>,
): Promise<T> {
  const host = await workspace.document(document);
  try {
    return await run(host);
  } catch (error) {
    throw otherDocumentProposal(workspace, document, proposalId, error);
  }
}

/** When the proposal ID belongs to another document, names that document instead of only reporting a missing proposal. */
function otherDocumentProposal(workspace: HostWorkspace, document: string, proposalId: unknown, error: unknown): unknown {
  if (typeof proposalId !== "string" || !(error instanceof ToolError) || error.body.code !== "proposal-unknown") return error;
  const owner = workspace.proposalDocument(proposalId);
  if (owner === undefined || owner === document) return error;
  return toolError("proposal-other-document", `Proposal ${proposalId} belongs to another document. Set document to ${owner}.`, {
    document: owner,
    proposalId,
  });
}

async function viewSlides(host: HostDocument, name: "render_slide" | "inspect_slide", input: SlideViewParams) {
  const params = slideViewInput(input);
  const { editor, tools } = host;
  let deck: Deck = editor.deck;
  // With a partial revision, the target is the replacing proposal; when the user approved first, it is the document right
  // after the approval. Whichever comes first, the AI checks the same content by proposal ID.
  const target = params.proposalId === undefined ? undefined : tools.proposalTarget(params.proposalId);
  if (target instanceof DeckToolError) throw hostError(target);
  const proposalId = target?.proposalId;
  const version = target?.status === "accepted" ? target.version : editor.version;
  if (params.version !== undefined && params.version !== version)
    throw toolError(
      "stale-version",
      target?.status === "accepted"
        ? // An approved proposal is matched at the version of its approval. This tells the AI that it differs from the version of read_deck (the current one).
          `Proposal ${target.proposalId} was accepted at version ${version}. Omit version or specify ${version} to inspect it. The live document is at version ${editor.version}.`
        : `Expected version ${params.version}, found ${version}. Read the latest version with read_deck.`,
      { version, ...(target?.status === "accepted" ? { latestVersion: editor.version } : {}) },
    );
  if (target?.status === "accepted") {
    deck = target.deck;
  } else {
    if (proposalId !== undefined) {
      const proposal = await host.prepareProposal(proposalId);
      if (!proposal.preview || proposal.version !== editor.version) throw hostError(tools.proposalError(proposalId));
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
  // Renders every slide from the document of one version, so the results share a version even if the document changes meanwhile.
  const results: Record<string, unknown>[] = [];
  for (const slideId of ids) {
    const view = viewDeck(deck, [deck.slides.find((s) => s.id === slideId)!]);
    // The rendering comes with the check results of the same version, so that one call shows a broken look that passes the check, and the reverse.
    // The host repeats the version, which the result states once.
    const { version: _, ...inspected } = await host.inspect(view, slideId, version);
    const issues = withEditSuggestions(deck, slideId, inspected.issues);
    if (name === "inspect_slide") results.push({ slideId, ...inspected, issues });
    else {
      const { mimeType, data } = await host.render(view, slideId, version, params.width ?? 1280);
      results.push({ slideId, mimeType, data, issues });
    }
  }
  // The result starts with the version that it shows, the current version when the document moved on, and the state of
  // the proposal, in the order of read_deck.
  const latest = editor.version;
  const head = {
    version,
    ...(latest !== version ? { latestVersion: latest } : {}),
    ...(target === undefined ? {} : proposalMetadata(target, latest)),
  };
  return params.single ? { ...head, ...results[0] } : { ...head, slides: results };
}

/** The input of render_slide and inspect_slide. slideId asks for one slide (the original form of result); slideIds, or neither, for several. */
type SlideViewParams = Static<typeof RenderSlideInput>;
function slideViewInput(params: SlideViewParams) {
  // "At most one of the two" would make the schema hard to read, so it is checked here.
  if (params.slideId !== undefined && params.slideIds !== undefined) throw invalid("Specify either slideId or slideIds.");
  return {
    single: params.slideId !== undefined,
    ...(params.slideId !== undefined ? { slideIds: [params.slideId] } : params.slideIds ? { slideIds: params.slideIds } : {}),
    ...(params.proposalId !== undefined ? { proposalId: params.proposalId } : {}),
    ...(params.version !== undefined ? { version: params.version } : {}),
    ...(params.width !== undefined ? { width: params.width } : {}),
  };
}

/** The document of a pending proposal. Throws an error with the reason when the proposal was replaced or expired. */
function proposalDeck(host: HostDocument, proposalId: string | undefined): Deck {
  if (proposalId === undefined) return host.editor.deck;
  const preview = host.proposal(proposalId).preview;
  if (!preview) throw hostError(host.tools.proposalError(proposalId));
  return preview;
}

/**
 * Runs a tool of llm-tools as the AI called it, or propose_image, whose checked input the host turns into propose_edits.
 */
async function propose(host: HostDocument, call: { name: string; input: Record<string, unknown> } | { image: ImageProposalInput }) {
  const name = "image" in call ? "propose_edits" : call.name;
  let input: unknown = "image" in call ? undefined : call.input;
  const staged: string[] = [];
  const release = () => {
    for (const id of staged) host.releaseImage(id);
  };
  let importedImage: { assetId: string; elementId: string } | undefined;
  let value: unknown;
  // Importing an image by path adds its registration edit at the start, and propose_image builds all of its edits. Error
  // positions are mapped back to the edits that the AI sent, and an error in an edit that the host added names that edit.
  let hostEdits: ImportedEdits = { common: 0 };
  try {
    if ("image" in call) {
      const params = call.image;
      if (params.baseVersion !== host.editor.version)
        throw toolError("stale-base", "The document changed. Read the latest version with read_deck.", { version: host.editor.version });
      const deck = proposalDeck(host, params.proposalId);
      if (!deck.slides.some((slide) => slide.id === params.slideId))
        throw toolError("not-found", "Target slide not found.", { slideId: params.slideId });
      const elementId = params.id ?? `picture-${uniqueId()}`;
      const { raster: asset, vector } = await host.stageImage(params.path, params.baseVersion);
      staged.push(asset.id);
      if (vector) staged.push(vector.id);
      const assetId = asset.id;
      importedImage = { assetId, elementId };
      const size = params.crop ? { pixelWidth: params.crop.width, pixelHeight: params.crop.height } : (vector ?? asset);
      const rect = imageProposalRect(deck, size, params.frame);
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
                  ...rect,
                },
              }
            : {
                type: "addImage",
                slideId: params.slideId,
                id: elementId,
                assetId,
                rect,
                mode: params.mode ?? "contain",
              },
        ],
      };
      // The AI sent no edits, so an error in the built edits is reported as the registration or the placement, not by number.
      const assetEdits = vector ? 2 : 1;
      hostEdits = { common: assetEdits + 1, name: (index) => (index < assetEdits ? "Register image" : "Place image") };
    }
    // Image paths are imported here, and the import, placement and deletion form one proposal (no intermediate state to approve).
    if (name === "propose_edits" && input && typeof input === "object") {
      const request = input as { baseVersion: number; label?: unknown; proposalId?: string; edits?: unknown[]; variants?: unknown[] };
      const common = Array.isArray(request.edits) ? request.edits : undefined;
      const sent = Array.isArray(request.variants) ? request.variants : [];
      // An alternative's own edits are a list of their own. An input that is not one is left to the checks of llm-tools.
      const alternatives = sent.map((variant) => {
        const edits = (variant as { edits?: unknown } | null)?.edits;
        return Array.isArray(edits) ? edits : undefined;
      });
      const commonPaths = common ? imagePaths(common) : [];
      const branchPaths = alternatives.map((edits) => (edits ? imagePaths(edits) : []));
      const paths = [...new Set([...commonPaths, ...branchPaths.flat()])];
      if (paths.length) {
        // Check what reading the images depends on first. The host compares baseVersion with the document while it reads
        // them, so an invalid one would otherwise be reported as a changed document.
        if (!Number.isInteger(request.baseVersion) || request.baseVersion < 0) throw invalid("Supply a non-negative integer baseVersion.");
        if (typeof request.label !== "string") throw invalid("Supply a proposal label.");
        if (request.proposalId !== undefined && typeof request.proposalId !== "string") throw invalid("Supply proposalId as a string.");
        const base = proposalDeck(host, request.proposalId);
        const assets = new Map<string, ImportedImage>();
        for (const path of paths) {
          const asset = await host.stageImage(path, request.baseVersion);
          staged.push(asset.raster.id);
          if (asset.vector) staged.push(asset.vector.id);
          assets.set(path, asset);
        }
        // One registration edit per image, and one more for the raster behind a vector.
        const registrations = (list: readonly string[]) => list.reduce((count, path) => count + (assets.get(path)!.vector ? 2 : 1), 0);
        // An image an alternative shares with the common edits is registered there. The rest belong to that alternative,
        // so that the images of the alternatives the user declines never reach the document.
        const own = branchPaths.map((list) => list.filter((path) => !commonPaths.includes(path)));
        const shared = registrations(commonPaths);
        const edits = common ? withImportedImages(common, assets, base.assets.length, commonPaths) : undefined;
        // Every alternative applies the common edits first, so its own registrations follow theirs among the assets.
        const variants = sent.map((variant, i) => {
          const branch = alternatives[i];
          if (!branch || !branchPaths[i]!.length) return variant;
          return { ...(variant as object), edits: withImportedImages(branch, assets, base.assets.length + shared, own[i]!) };
        });
        hostEdits = { common: shared, variants: own.map(registrations) };
        input = { ...request, ...(edits ? { edits } : {}), ...(sent.length ? { variants } : {}) };
      }
    }
    const outcome = await host.tools.runAsync(
      name,
      input,
      async (deck, command) => {
        const layout = await host.layout(layoutDeck(deck, command), command);
        staged.push(...layout.staged);
        // A new placement sends no existing content, and a re-placement sends only the target slide. The host resolves the insertion position.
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
    if (!outcome.ok) throw new ToolError(originalEditPositions(outcome.error.body, hostEdits));
    value = outcome.value;
  } catch (error) {
    release();
    throw error;
  }
  // The proposal exists, so the imported images are kept even if notifying the screen fails.
  const proposalId = (value as { proposalId?: unknown }).proposalId;
  if ((name === "propose_edits" || name === "propose_extension") && typeof proposalId === "string") {
    const replaced = (input as { proposalId?: unknown } | null)?.proposalId;
    await host.proposed(proposalId, typeof replaced === "string" ? replaced : undefined);
  }
  return importedImage ? { ...(value as object), ...importedImage } : value;
}
