import { type Deck, type Diagnostic, Editor, type EditorOptions as EditorSettings, OperationError, validateDeck } from "@ptica/core";
import { customElements, type DrawingCapabilities, type EditorDrawing, type EditorOptions, ExtensionRegistry } from "@ptica/core/app-api";
import type { Deck as DrawingDeck } from "@ptica/core/drawing";
import { type DocumentData, loadDocument as loadArchive, type SaveDocumentOptions } from "@ptica/document";
import { saveCheckedDocument } from "@ptica/document/engine";
import {
  DeckValidationError,
  type ExportOptions,
  type ExportResult,
  type ImportDiagnostic,
  type ImportOptions,
  type PptxDiagramBindingReader,
  type PptxGraphicFrameReader,
  type PptxGraphicFrameWriter,
} from "@ptica/ooxml";
import type { PptxDiagramGroupWriter } from "@ptica/ooxml/adapter";
import { basicDrawing, ElementLocator, type PptxExportProfile, type PptxImportProfile, readPptx, writePptx } from "@ptica/ooxml/engine";
import type { DrawStaticImages } from "@ptica/renderer/adapter";

import { distinctDiagnostics } from "./diagnostics.ts";
import { storeDrawingOperations } from "./drawing-operations.ts";
import { ExporterRegistry } from "./exporters.ts";
import { replaceWithUnsupported } from "./unsupported-elements.ts";

/**
 * An extension for createSlideSdk, which works without a DOM. Extension packages export one bundle for each layer:
 * - the main entry exports the extension for this layer (for example officeExtension), which hosts without a DOM pass
 *   to createSlideSdk;
 * - ./renderer exports the bundle with the renderers of the custom elements (for example officeRenderExtension), which
 *   a host that renders slides passes to createRenderSdk of @ptica/sdk/render;
 * - ./ui exports the parts of the standard UI and the plugins of the canvas, if the extension has any.
 *
 * View is the drawing form that the extension's drawing resolves documents to. Extensions without a drawing leave it.
 */
export interface SlideExtension<View extends DrawingDeck = DrawingDeck> {
  id: string;
  model?: ExtensionRegistry;
  /**
   * PPTX import. A reader of an extension registered later takes precedence, and a reader that declines passes the
   * frame to the reader before it. Fallback readers come before the readers of every extension.
   */
  import?: {
    readers?: readonly PptxGraphicFrameReader[];
    fallbackReaders?: readonly PptxGraphicFrameReader[];
    diagramBindingReader?: PptxDiagramBindingReader;
  };
  export?: { writers?: readonly PptxGraphicFrameWriter[]; groupWriter?: PptxDiagramGroupWriter };
  /** Exports to formats other than PPTX, such as JSON. The SDK checks the document and gives each a frozen copy. */
  exporters?: readonly DocumentExporter[];
  /**
   * Maps the stored form of documents, basic values with the data of extensions, to the drawing form, the values that
   * rendering, measuring and PPTX output use. The type that resolve returns becomes the drawing form of the SDK. An
   * editor freezes the values that resolve returns in place. Return new values or values of the input, and do not change
   * them afterwards.
   */
  drawing?: Pick<EditorDrawing, "store" | "capabilities" | "validate" | "diagnosticReuse"> & { resolve(deck: DrawingDeck): View };
}

/** An export to a format other than PPTX, which a host offers by its label. */
export interface DocumentExporter {
  id: string;
  label: string;
  mimeType: string;
  extension: string;
  export(deck: Deck): ExportResult<Uint8Array> | Promise<ExportResult<Uint8Array>>;
}

/**
 * The result of createSlideSdk. A host takes one and gets from it the editors, .ptica and PPTX import and export, and
 * the exports of its extensions. It needs no DOM: createRenderSdk of @ptica/sdk/render adds rendering.
 *
 * Documents have two forms. The stored form, Deck, holds basic values with the data of the extensions: hosts save it
 * and editors edit it. The drawing form, View, holds the values that the extensions resolve, such as the fills and
 * geometries of Office: rendering and measuring use it. createSlideSdk takes View from the registered extensions, so
 * an SDK with the Office extension gives the Office document type, and an SDK without drawing extensions gives Deck.
 * A host that takes an SDK of any extensions uses SlideSdk without a type argument.
 */
export interface SlideSdk<View extends DrawingDeck = DrawingDeck> {
  readonly extensions: ExtensionRegistry;
  /**
   * Convert a document in either form to the stored form, check it and its drawing view, and convert the data of an
   * older version of an extension. Pass validate: false when the result goes straight into an Editor created with
   * editorOptions: the Editor does the checks and the conversion itself, and checking a large document twice took about
   * half of the time to open it.
   */
  storeDocument(deck: View | Deck, options?: { validate?: boolean }): Deck;
  /** Resolve a document in the stored form to the drawing form of the registered extensions. */
  drawingDocument(deck: Deck): View;
  /** The Editor options with the registered extensions and drawing, for hosts that create a subclass of Editor. */
  editorOptions(options?: EditorSettings): EditorOptions;
  createEditor(deck: Deck, options?: EditorSettings): Editor;
  /**
   * Read a .ptica file. Besides the migration and checks of the core, it checks the data of the extensions and the
   * drawing view, as storeDocument does. The deck is in the stored form with the extension data in the registered
   * versions, and diagnostics hold warnings about what loading repaired. Pass validate: false when the deck goes straight
   * into an Editor of this SDK, which checks the same.
   */
  loadDocument(bytes: Uint8Array, options?: { maxBytes?: number; validate?: boolean }): DocumentData;
  /** Write a .ptica file of a document in either form, after the checks of loadDocument, so that the file opens again. */
  saveDocument(deck: View | Deck, images: Readonly<Record<string, Uint8Array>>, options?: SaveDocumentOptions): Uint8Array;
  importPptx(
    bytes: Uint8Array,
    options?: ImportOptions,
  ): { deck: Deck; images: Record<string, Uint8Array>; diagnostics: ImportDiagnostic[] };
  /**
   * Write a PPTX. A custom element that neither its extension nor a writer converts to PowerPoint content goes in as a
   * static image, which drawStaticImages draws, such as the output.drawStaticImages of a canvas. Without it, this layer
   * cannot draw: it writes such an element as an unsupported box and returns a warning that names it. An invalid
   * document rejects with a DeckValidationError, an OperationError with the code invalid-document, that carries every
   * error. Each diagnostic gives its position in deck, such as ["slides", 0, "elements", 1].
   */
  exportPptx(
    deck: Deck,
    images?: Readonly<Record<string, Uint8Array>>,
    options?: ExportOptions & { drawStaticImages?: DrawStaticImages },
  ): Promise<{ data: Uint8Array; diagnostics: Diagnostic[] }>;
  /** The exports to other formats that the extensions add, for a menu. */
  readonly exporters: readonly Pick<DocumentExporter, "id" | "label" | "mimeType" | "extension">[];
  exportAs(id: string, deck: Deck): Promise<ExportResult<Uint8Array>>;
}

// Only View is inferred, from the drawings of the extensions, so that each extension is checked as a SlideExtension and
// a misspelled key is an error. Without drawings View is the stored form.
export function createSlideSdk<View extends DrawingDeck = Deck>(...plugins: SlideExtension<View>[]): SlideSdk<View> {
  if (new Set(plugins.map((plugin) => plugin.id)).size !== plugins.length)
    throw new OperationError("duplicate-id", "Duplicate SDK extension IDs.");
  const models = ExtensionRegistry.combine(...plugins.flatMap((p) => (p.model ? [p.model] : [])));
  const drawings = plugins.flatMap((p) => (p.drawing ? [p.drawing] : []));
  const resolve = (deck: DrawingDeck) => drawings.reduce((d, adapter) => adapter.resolve(d), deck);
  const store = (deck: DrawingDeck) => drawings.reduceRight((d, adapter) => adapter.store(d), deck);
  const validateView = (view: DrawingDeck) => drawings.flatMap((adapter) => adapter.validate?.(view) ?? []);
  const checkDocument = (document: DrawingDeck, view: DrawingDeck) =>
    distinctDiagnostics([...validateDeck(document), ...validateView(view)]);
  // 複数の投影を重ねると、他の投影が別のスライドの描画値を変える場合もある。
  const singleDrawing = drawings.length === 1 ? drawings[0] : undefined;
  const reuse = singleDrawing?.diagnosticReuse;
  const sdkReuse = reuse && {
    resolve,
    validate: validateView,
    preservesDiagnostics: reuse.preservesDiagnostics.bind(reuse),
    ...(reuse.model ? { model: reuse.model } : {}),
  };
  // The resolved drawing form holds a value when the drawing of any extension resolves documents to it.
  const fullWhenAny = (capability: keyof DrawingCapabilities) =>
    drawings.some((adapter) => adapter.capabilities?.[capability] === "full") ? "full" : "basic";
  const drawing: EditorDrawing | undefined = drawings.length
    ? {
        capabilities: { gradients: fullWhenAny("gradients"), geometries: fullWhenAny("geometries") },
        validate: validateView,
        get diagnosticReuse() {
          if (!reuse || singleDrawing?.diagnosticReuse !== reuse) return undefined;
          return singleDrawing.resolve === reuse.resolve && singleDrawing.validate === reuse.validate ? sdkReuse : undefined;
        },
        resolve,
        store,
        storeOperations: (document, view, operations) => storeDrawingOperations(store, document, view, operations),
      }
    : undefined;
  const single = <T>(values: T[], name: string): T | undefined => {
    if (values.length > 1) throw new OperationError("extension-conflict", `Only one ${name} can be registered.`);
    return values[0];
  };
  const diagram = single(
    plugins.flatMap((p) => (p.import?.diagramBindingReader ? [p.import.diagramBindingReader] : [])),
    "diagram binding reader",
  );
  const groupWriter = single(
    plugins.flatMap((p) => (p.export?.groupWriter ? [p.export.groupWriter] : [])),
    "group writer",
  );
  const importProfile: PptxImportProfile = {
    fallbackReaders: plugins.flatMap((p) => p.import?.fallbackReaders ?? []),
    readerGroups: plugins.map((p) => p.import?.readers ?? []),
    ...(diagram && { diagramBindingReader: diagram }),
    validateDocument: (deck) => checkDocument(deck, resolve(deck)),
    projectDrawing: (deck) => basicDrawing(store(deck)),
  };
  const exportProfile: PptxExportProfile = {
    validateDocument: (view) => checkDocument(store(view), view),
    extensions: models,
    writers: plugins.flatMap((p) => p.export?.writers ?? []),
    ...(groupWriter && { groupWriter }),
  };
  // The checks of an Editor beyond those of the core, which reading and writing a .ptica file already make.
  const extensionChecks = (document: DrawingDeck) => [...models.diagnostics(document as Deck), ...validateView(resolve(document))];
  const exporters = new ExporterRegistry(
    plugins.flatMap((p) => p.exporters ?? []),
    extensionChecks,
  );
  const requireValid = (diagnostics: Diagnostic[]) => {
    const error = diagnostics.find((d) => d.severity === "error");
    if (error) throw new OperationError("invalid-document", error.message);
  };
  // The same checks as an Editor that opens the document. Those of the extensions read the document as the core defines
  // it, so the core's come first.
  const requireStorable = (document: DrawingDeck) => {
    requireValid(validateDeck(document));
    requireValid(extensionChecks(document));
  };
  // Converting the data of an extension keeps the stored form.
  const currentVersions = (document: DrawingDeck, validate: boolean) => {
    const current = models.prepare(document);
    if (validate) requireValid(extensionChecks(current));
    return current as Deck;
  };
  // A drawing converts a view that its check accepts. When it fails on one that its check refuses, such as a document of
  // the wrong shape from a file, the document is invalid, and the error of the conversion is the cause.
  const storeView = (view: DrawingDeck) => {
    try {
      return store(view);
    } catch (error) {
      const refusal = error instanceof OperationError ? undefined : validateView(view).find((d) => d.severity === "error");
      if (refusal) throw new OperationError("invalid-document", refusal.message, { cause: error });
      throw error;
    }
  };
  function editorOptions(options: EditorSettings = {}): EditorOptions {
    return { ...options, extensions: models, ...(drawing && { drawing }) };
  }
  return {
    extensions: models,
    storeDocument(view, options = {}) {
      const document = storeView(view);
      if (options.validate === false) return document as Deck;
      requireValid(validateDeck(document));
      return currentVersions(document, true);
    },
    // Without drawings the stored form is the drawing form; the drawings resolve to View.
    drawingDocument: (deck) => resolve(deck) as View,
    editorOptions,
    createEditor(deck, options = {}) {
      return new Editor(deck, editorOptions(options));
    },
    loadDocument(bytes, options = {}) {
      const data = loadArchive(bytes, options.maxBytes);
      return { ...data, deck: currentVersions(data.deck, options.validate !== false) };
    },
    saveDocument(view, images, options) {
      const document = storeView(view);
      requireStorable(document);
      return saveCheckedDocument(document as Deck, images, options);
    },
    importPptx(bytes, options = {}) {
      const result = readPptx(bytes, options, importProfile);
      return { ...result, deck: result.deck as Deck };
    },
    async exportPptx(deck, images = {}, { drawStaticImages, ...options } = {}) {
      const stored = validateDeck(deck);
      const errors = stored.filter((d) => d.severity === "error");
      if (errors.length) throw new DeckValidationError(errors);
      const view = resolve(models.prepare(deck));
      // The prepared deck is the stored form of view, so writing view checks only its drawing again.
      const validateDocument = (document: DrawingDeck) =>
        document === view ? distinctDiagnostics([...stored, ...validateView(view)]) : checkDocument(store(document), document);
      const writers = exportProfile.writers ?? [];
      const needsImage = (el: ReturnType<typeof customElements>[number]) => {
        const model = models.definition(el.extension);
        return (
          !(model?.version === el.dataVersion && model.toNative) &&
          !writers.some((writer) => writer.extension === el.extension && writer.dataVersion === el.dataVersion)
        );
      };
      const ids = new Set(
        customElements(view)
          .filter(needsImage)
          .map((el) => el.id),
      );
      const prepared = !ids.size
        ? { deck: view, images, diagnostics: [] }
        : drawStaticImages
          ? await drawStaticImages(view, images, ids)
          : replaceWithUnsupported(view, images, ids);
      const result = writePptx(
        prepared.deck,
        {
          ...options,
          resolveAsset: (asset) => {
            const bytes =
              (Object.hasOwn(prepared.images, asset.id) ? prepared.images[asset.id] : undefined) ?? options.resolveAsset?.(asset);
            if (!bytes) throw new OperationError("missing-media", `Image data is missing: ${asset.id}`);
            return bytes;
          },
        },
        { ...exportProfile, validateDocument },
      );
      // Preparing names the custom elements by ID, and writePptx gives positions in the prepared copy.
      const locator = new ElementLocator(deck);
      const diagnostics = [...prepared.diagnostics, ...result.diagnostics].map((d) => locator.locate(d, prepared.deck));
      return { data: result.data, diagnostics };
    },
    exporters: exporters.list(),
    exportAs: (id, deck) => exporters.export(id, deck),
  };
}
