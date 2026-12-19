import { type Deck, type Diagnostic, Editor, type EditorOptions as EditorSettings, validateDeck } from "@ptica/core";
import { customElements, type EditorDrawing, type EditorOptions, ExtensionRegistry } from "@ptica/core/app-api";
import type { Deck as DrawingDeck } from "@ptica/core/drawing";
import type { ExportOptions, ImportDiagnostic, ImportOptions } from "@ptica/ooxml";
import { type PptxExportProfile, type PptxImportProfile, readPptx, writePptx } from "@ptica/ooxml/adapter";
import { basicDrawing } from "@ptica/ooxml/engine";
import { CustomRendererRegistry, type RenderOptions, renderSlide } from "@ptica/renderer";
import { prepareCustomAssetSelection } from "@ptica/renderer/adapter";

import { storeDrawingOperations } from "./drawing-operations.ts";

/**
 * An extension for createSlideSdk. Extension packages lay out their entry points the same way:
 * - the main entry exports the extension without renderers (for example officeExtension), which hosts without a DOM
 *   use as it is;
 * - ./renderer exports a create…Renderers() function for the custom elements that the extension adds, which a host
 *   that renders slides adds:
 *   createSlideSdk({ ...officeExtension, renderers: createOfficeRenderers() });
 * - ./ui exports the parts of the standard UI and the plugins of the canvas, if the extension has any.
 *
 * View is the drawing form that the extension's drawing resolves documents to. Extensions without a drawing leave it.
 */
export interface SlideExtension<View extends DrawingDeck = DrawingDeck> {
  id: string;
  model?: ExtensionRegistry;
  renderers?: CustomRendererRegistry;
  diagramTextIds?: RenderOptions["diagramTextIds"];
  import?: Pick<PptxImportProfile, "readers" | "fallbackReaders" | "diagramBindingReader"> & Pick<ImportOptions, "elementReaders">;
  export?: Pick<PptxExportProfile, "writers" | "groupWriter"> & Pick<ExportOptions, "elementWriters" | "groupFrameWriters">;
  /**
   * Maps the stored form of documents, basic values with the data of extensions, to the drawing form, the values that
   * rendering, measuring and PPTX output use. The type that resolve returns becomes the drawing form of the SDK.
   */
  drawing?: Pick<EditorDrawing, "store" | "profile" | "validate" | "diagnosticReuse"> & { resolve(deck: DrawingDeck): View };
}

/**
 * The result of createSlideSdk. A host takes one and gets from it the editors, rendering and PPTX import and export.
 *
 * Documents have two forms. The stored form, Deck, holds basic values with the data of the extensions: hosts save it
 * and editors edit it. The drawing form, View, holds the values that the extensions resolve, such as the fills and
 * geometries of Office: rendering and measuring use it. createSlideSdk takes View from the registered extensions, so
 * an SDK with the Office extension gives the Office document type, and an SDK without drawing extensions gives Deck.
 * A host that takes an SDK of any extensions uses SlideSdk without a type argument.
 */
export interface SlideSdk<View extends DrawingDeck = DrawingDeck> {
  readonly extensions: ExtensionRegistry;
  readonly customRenderers: CustomRendererRegistry;
  /** Give a host that shows documents in the drawing form, such as a canvas, the checks and rendering of the SDK. */
  renderOptions(options: RenderOptions): RenderOptions;
  /**
   * Convert a document in either form to the stored form, and check it and its drawing view. Pass validate: false
   * when the result goes straight into an Editor created with editorOptions: the Editor checks both itself, and
   * checking a large document twice took about half of the time to open it.
   */
  storeDocument(deck: View | Deck, options?: { validate?: boolean }): Deck;
  /** Resolve a document in the stored form to the drawing form of the registered extensions. */
  drawingDocument(deck: Deck): View;
  /** The Editor options with the registered extensions and drawing, for hosts that create a subclass of Editor. */
  editorOptions(options?: EditorSettings): EditorOptions;
  createEditor(deck: Deck, options?: EditorSettings): Editor;
  renderSlide(deck: Deck, slideId: string, options?: RenderOptions): HTMLElement;
  importPptx(
    bytes: Uint8Array,
    options?: ImportOptions,
  ): { deck: Deck; images: Record<string, Uint8Array>; diagnostics: ImportDiagnostic[] };
  exportPptx(
    deck: Deck,
    images?: Record<string, Uint8Array>,
    options?: ExportOptions,
    render?: RenderOptions,
  ): Promise<{ data: Uint8Array; diagnostics: Diagnostic[] }>;
}

// Only View is inferred, from the drawings of the extensions, so that each extension is checked as a SlideExtension and
// a misspelled key is an error. Without drawings View is the stored form.
export function createSlideSdk<View extends DrawingDeck = Deck>(...plugins: SlideExtension<View>[]): SlideSdk<View> {
  if (new Set(plugins.map((plugin) => plugin.id)).size !== plugins.length) throw new Error("Duplicate SDK extension IDs.");
  const models = ExtensionRegistry.combine(...plugins.flatMap((p) => (p.model ? [p.model] : [])));
  const renderers = CustomRendererRegistry.combine(...plugins.flatMap((p) => (p.renderers ? [p.renderers] : [])));
  const drawings = plugins.flatMap((p) => (p.drawing ? [p.drawing] : []));
  const resolve = (deck: DrawingDeck) => drawings.reduce((d, adapter) => adapter.resolve(d), deck);
  const store = (deck: DrawingDeck) => drawings.reduceRight((d, adapter) => adapter.store(d), deck);
  const validateView = (view: DrawingDeck) => drawings.flatMap((adapter) => adapter.validate?.(view) ?? []);
  // 複数の投影を重ねると、他の投影が別のスライドの描画値を変える場合もある。
  const singleDrawing = drawings.length === 1 ? drawings[0] : undefined;
  const reuse = singleDrawing?.diagnosticReuse;
  const sdkReuse = reuse && {
    resolve,
    validate: validateView,
    preservesDiagnostics: reuse.preservesDiagnostics.bind(reuse),
    ...(reuse.model ? { model: reuse.model } : {}),
  };
  const drawing: EditorDrawing | undefined = drawings.length
    ? {
        profile: drawings.some((adapter) => adapter.profile === "office") ? "office" : "basic",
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
    if (values.length > 1) throw new Error(`Only one ${name} can be registered.`);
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
    validateDocument: (deck) => [...validateDeck(deck), ...validateView(resolve(deck))],
    projectDrawing: (deck) => basicDrawing(store(deck)),
  };
  const exportProfile: PptxExportProfile = {
    validateDocument: (view) => [...validateDeck(store(view)), ...validateView(view)],
    extensions: models,
    writers: plugins.flatMap((p) => p.export?.writers ?? []),
    ...(groupWriter && { groupWriter }),
  };
  const elementReaders = plugins.flatMap((p) => p.import?.elementReaders ?? []);
  const elementWriters = plugins.flatMap((p) => p.export?.elementWriters ?? []);
  const groupFrameWriters = plugins.flatMap((p) => p.export?.groupFrameWriters ?? []);
  const diagramReaders = plugins.flatMap((p) => (p.diagramTextIds ? [p.diagramTextIds] : []));
  function renderOptions(options: RenderOptions): RenderOptions {
    return {
      ...options,
      validateDocument: exportProfile.validateDocument!,
      customRenderers: renderers,
      diagramTextIds: (group) => {
        for (const reader of diagramReaders) {
          const ids = reader(group);
          if (ids) return ids;
        }
        return undefined;
      },
    };
  }
  function editorOptions(options: EditorSettings = {}): EditorOptions {
    return { ...options, extensions: models, ...(drawing && { drawing }) };
  }
  return {
    extensions: models,
    customRenderers: renderers,
    renderOptions,
    storeDocument(view, options = {}) {
      const document = store(view);
      if (options.validate === false) return document as Deck;
      // The same checks as an Editor that opens the document, including the data of each extension.
      const errors = [...validateDeck(document), ...models.diagnostics(document as Deck), ...validateView(resolve(document))];
      const error = errors.find((d) => d.severity === "error");
      if (error) throw new Error(error.message);
      return document as Deck;
    },
    // Without drawings the stored form is the drawing form; the drawings resolve to View.
    drawingDocument: (deck) => resolve(deck) as View,
    editorOptions,
    createEditor(deck, options = {}) {
      return new Editor(deck, editorOptions(options));
    },
    renderSlide(deck, slideId, options = {}) {
      const view = resolve(deck),
        slide = view.slides.find((s) => s.id === slideId);
      if (!slide) throw new Error(`Slide not found: ${slideId}`);
      return renderSlide(view, slide, renderOptions(options));
    },
    importPptx(bytes, options = {}) {
      const result = readPptx(bytes, { ...options, elementReaders: [...elementReaders, ...(options.elementReaders ?? [])] }, importProfile);
      return { ...result, deck: result.deck as Deck };
    },
    async exportPptx(deck, images = {}, options = {}, render = {}) {
      const invalid = validateDeck(deck).find((d) => d.severity === "error");
      if (invalid) throw new Error(invalid.message);
      const view = resolve(deck);
      const writers = [...(exportProfile.writers ?? []), ...(options.graphicFrameWriters ?? [])];
      // An element without a renderer is prepared too, which reports that this host cannot draw it.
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
      const prepared = ids.size
        ? await prepareCustomAssetSelection(view, images, renderOptions(render), ids)
        : { deck: view, images, diagnostics: [] };
      const result = writePptx(
        prepared.deck,
        {
          ...options,
          extensions: models,
          elementWriters: [...elementWriters, ...(options.elementWriters ?? [])],
          groupFrameWriters: [...groupFrameWriters, ...(options.groupFrameWriters ?? [])],
          resolveAsset: (asset) => {
            const bytes =
              (Object.hasOwn(prepared.images, asset.id) ? prepared.images[asset.id] : undefined) ?? options.resolveAsset?.(asset);
            if (!bytes) throw new Error(`Image data is missing: ${asset.id}`);
            return bytes;
          },
        },
        exportProfile,
      );
      return { data: result.data, diagnostics: [...prepared.diagnostics, ...result.diagnostics] };
    },
  };
}
