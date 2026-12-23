// The definitions and calls of the tools that a host offers to AI over MCP. The VS Code extension and the headless page
// of the evaluation use this same layer, so the evaluation measures the interface that ships: the definitions, the
// checks of input, how an agent's edit reaches the document and the shape of errors.
// The host implements listing, rendering, measuring and importing images as HostWorkspace and HostDocument. This layer
// uses no API of VS Code, of Node.js or of the DOM.
import type { Deck, Operation, SlideIssue } from "@ptica/core/app-api";
import {
  type DeckToolError,
  type DeckTools,
  type LayoutCommand,
  type ToolDefinition,
  type ToolOutcome,
  withEditSuggestions,
} from "@ptica/llm-tools";
import { type Static, type TSchema, Type } from "typebox";
import { type ImportedImage, imagePaths, withAssetIds } from "./image-paths.ts";
import { type InsertImage, InsertImageInput, imageRect } from "./insert-image.ts";
import type { DocumentSession } from "./session.ts";
import { ToolError, toolError } from "./tool-error.ts";
import { checkInput, publicSchema } from "./tool-input.ts";
import { uniqueId } from "./unique-id.ts";
import { layoutDeck, type TextMeasurement, textMeasurement, viewDeck } from "./view-data.ts";

export const MAX_BATCH_SLIDES = 30;

/** One open document, with what the host does on its screen for a call. */
export interface HostDocument {
  readonly session: DocumentSession;
  /**
   * Waits until the person neither composes text nor drags, and what they entered is in the session. Throws editor-busy
   * when that takes too long. A call waits before it reads the document and again before it writes.
   */
  settle(): Promise<void>;
  inspect(deck: Deck, slideId: string, version: number): Promise<{ issues: SlideIssue[] } & Record<string, unknown>>;
  render(deck: Deck, slideId: string, version: number, width: number): Promise<{ mimeType: string; data: string }>;
  listFonts(families: string[] | undefined): Promise<unknown>;
  /** Measures and expands a layout command. Keeps the images that it makes until releaseImage, and returns their IDs. */
  layout(deck: Deck, command: LayoutCommand): Promise<{ operations: Operation[]; staged: string[] }>;
  /** The operations that fit the text of a write to its box, or the box to it. */
  measure(write: TextMeasurement): Promise<Operation[]>;
  /** Reads a workspace image and keeps it until releaseImage. The session's write gives the document those that it uses. */
  stageImage(path: string): Promise<ImportedImage>;
  /** The call that read the image has ended, whether the document uses the image by now or not. */
  releaseImage(id: string): void;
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
}

export type McpToolDefinition = { name: string; description: string; inputSchema: Record<string, unknown> };

const DocumentUri = Type.String({ description: "Document URI from list_documents" });
const slideView = {
  document: DocumentUri,
  slideId: Type.Optional(Type.String()),
  slideIds: Type.Optional(Type.Array(Type.String(), { minItems: 1, maxItems: MAX_BATCH_SLIDES, uniqueItems: true })),
  version: Type.Optional(Type.Integer({ minimum: 0, description: "Expected document version returned by read_deck or edit_deck" })),
};
const InspectSlideInput = Type.Object(slideView, { additionalProperties: false });
const RenderSlideInput = Type.Object(
  { ...slideView, width: Type.Optional(Type.Integer({ minimum: 64, maximum: 2048 })) },
  { additionalProperties: false },
);
const viewDescription = (render: boolean) =>
  `${
    render
      ? "Return a slide PNG and inspection issues from the same version. Check your edits with it."
      : "Inspect slide bounds, text overflow, overlapping lines within a text frame, and stretched images. Dimensions and overflow use points. Pass suggestions[].edit directly to edit_deck when present."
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
  hostTool("insert_image", {
    description:
      "Insert a workspace PNG, JPEG, GIF, or SVG, as edit_deck does with edits. path is relative to the document workspace or absolute within it. Maximum 20 MiB. frame is a box in points that the image fits in proportionally: mode contain (default) centers the whole image in it, and cover crops the image to fill it. Without frame, the image is centered and scaled to fit 70% of the slide's width and height. crop selects a region in original pixels. To give the image other proportions, pass both width and height to updateContent for the placed image.",
    input: InsertImageInput,
    message: "Supply baseVersion, slideId, path, title, and valid image insertion options.",
    run: (workspace, input) => inDocument(workspace, input.document, (host) => insertImage(host, input)),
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
      "Create and open a .ptica slide document at a new workspace path, e.g. slides/report.ptica. Use edit_deck to change its content.",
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
    run: (workspace, input) => inDocument(workspace, input.document, (host) => host.listFonts(input.families)),
  }),
  hostTool("inspect_slide", {
    description: viewDescription(false),
    input: InspectSlideInput,
    message: "Use slideId for one slide or slideIds for distinct slide IDs. See diagnostics for the input location.",
    run: (workspace, input) => inDocument(workspace, input.document, (host) => viewSlides(host, "inspect_slide", input)),
  }),
  hostTool("render_slide", {
    description: viewDescription(true),
    input: RenderSlideInput,
    message:
      "Use slideId for one slide or slideIds for distinct slide IDs. Render width must be 64–2048. See diagnostics for the input location.",
    run: (workspace, input) => inDocument(workspace, input.document, (host) => viewSlides(host, "render_slide", input)),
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
  return inDocument(workspace, document, (host) => (name === "edit_deck" ? editDeck(host, input) : callDeckTool(host, name, input)));
}

/** Runs a call on the open document, once the person's input is in it. */
async function inDocument<T>(workspace: HostWorkspace, document: string, run: (host: HostDocument) => Promise<T>): Promise<T> {
  const host = await workspace.document(document);
  await host.settle();
  return run(host);
}

async function viewSlides(host: HostDocument, name: "render_slide" | "inspect_slide", input: SlideViewParams) {
  const params = slideViewInput(input);
  // The document of one version, which the results share even if the document changes meanwhile.
  const { deck, version } = host.session.editor;
  if (params.version !== undefined && params.version !== version)
    throw toolError("stale-version", `Expected version ${params.version}, found ${version}. Read the latest version with read_deck.`, {
      version,
    });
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
  // Only a picture shows what the slides hold. The issues of inspect_slide name elements without their content.
  host.session.shown({ deck, version }, name === "render_slide" ? ids : []);
  const latest = host.session.editor.version;
  const head = { version, ...(latest !== version ? { latestVersion: latest } : {}) };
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
    ...(params.version !== undefined ? { version: params.version } : {}),
    ...(params.width !== undefined ? { width: params.width } : {}),
  };
}

/** Runs edit_deck. The images that its edits name by path are read first and go into the document with the edits. */
async function editDeck(host: HostDocument, input: Record<string, unknown>): Promise<unknown> {
  const { edits } = input;
  const paths = Array.isArray(edits) ? imagePaths(edits) : [];
  return withImages(host, paths, (images) => {
    const placed = paths.length ? { ...input, edits: withAssetIds(edits as unknown[], images) } : input;
    return callDeckTool(host, "edit_deck", placed, [...images.values()]);
  });
}

/** insert_image, as an edit of edit_deck. The agent sent no edits, so an error speaks of the image rather than of an edit. */
async function insertImage(host: HostDocument, input: InsertImage): Promise<unknown> {
  const { document: _, slideId, path, id, mode = "contain", crop, frame, ...write } = input;
  const { deck } = host.session.editor;
  if (!deck.slides.some((slide) => slide.id === slideId)) throw toolError("not-found", "Target slide not found.", { slideId });
  const elementId = id ?? `picture-${uniqueId()}`;
  return withImages(host, [path], async (images) => {
    const image = images.get(path)!;
    const { raster, vector } = image;
    const size = crop ? { pixelWidth: crop.width, pixelHeight: crop.height } : (vector ?? raster);
    const rect = imageRect(deck, size, frame);
    const edit =
      crop || vector
        ? {
            type: "addContent",
            slideId,
            content: {
              type: "image",
              id: elementId,
              assetId: raster.id,
              ...(vector ? { vectorAssetId: vector.id } : {}),
              ...(crop ? { crop } : { mode }),
              ...rect,
            },
          }
        : { type: "addImage", slideId, id: elementId, assetId: raster.id, rect, mode };
    try {
      const result = await callDeckTool(host, "edit_deck", { ...write, edits: [edit] }, [image]);
      return { ...(result as object), assetId: raster.id, elementId };
    } catch (error) {
      if (!(error instanceof ToolError) || error.body.index === undefined) throw error;
      const { index: __, ...body } = error.body;
      throw new ToolError({ ...body, error: body.error.replace("edits[0]", "the image") });
    }
  });
}

/** Reads the images for one call and lets go of them when it ends. */
async function withImages<T>(
  host: HostDocument,
  paths: readonly string[],
  run: (images: ReadonlyMap<string, ImportedImage>) => Promise<T>,
): Promise<T> {
  const images = new Map<string, ImportedImage>();
  try {
    for (const path of paths) images.set(path, await host.stageImage(path));
    return await run(images);
  } finally {
    for (const { raster, vector } of images.values()) for (const asset of vector ? [vector, raster] : [raster]) host.releaseImage(asset.id);
  }
}

/** Runs a tool of llm-tools on the session, with what the host's screen does for it. */
async function callDeckTool(
  { session, ...host }: HostDocument,
  name: string,
  input: unknown,
  images: readonly ImportedImage[] = [],
): Promise<unknown> {
  const staged: string[] = [];
  try {
    return resultOf(
      await session.run(name, input, {
        assets: images.flatMap(({ raster, vector }) => (vector ? [vector, raster] : [raster])),
        settle: () => host.settle(),
        measure: async (proposal) => {
          const write = textMeasurement(proposal);
          return write ? host.measure(write) : [];
        },
        layout: async (deck, command) => {
          const layout = await host.layout(layoutDeck(deck, command), command);
          staged.push(...layout.staged);
          // A new placement sends no existing content, and a re-placement sends only the target slide. The insertion position comes from the deck here.
          return layout.operations.map((op) =>
            op.type === "insertSlide" && command.type === "composeSlide"
              ? { ...op, index: command.index ?? deck.slides.length }
              : op.type === "insertElement" && command.type === "addContent"
                ? { ...op, index: deck.slides.find((s) => s.id === op.slideId)?.elements.length ?? 0 }
                : op,
          );
        },
      }),
    );
  } finally {
    for (const id of staged) host.releaseImage(id);
  }
}
