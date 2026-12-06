import { customElements, type Deck, Editor, type EditorOptions, ExtensionRegistry, validateDeck } from "@ptica/core";
import type { Deck as DrawingDeck } from "@ptica/core/drawing";
import type { EditorDrawing } from "@ptica/core/engine";
import type { ExportOptions, ImportOptions } from "@ptica/ooxml";
import { basicDrawing, type PptxExportProfile, type PptxImportProfile, readPptx, writePptx } from "@ptica/ooxml/adapter";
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
 */
export interface SlideExtension {
  id: string;
  model?: ExtensionRegistry;
  renderers?: CustomRendererRegistry;
  diagramTextIds?: RenderOptions["diagramTextIds"];
  import?: Pick<PptxImportProfile, "readers" | "fallbackReaders" | "diagramBindingReader"> & Pick<ImportOptions, "elementReaders">;
  export?: Pick<PptxExportProfile, "writers" | "groupWriter"> & Pick<ExportOptions, "elementWriters" | "groupFrameWriters">;
  /** 表示・入出力時の解決済みの表現と、基本値＋拡張データの保存表現を対応付ける。 */
  drawing?: Pick<EditorDrawing, "resolve" | "store" | "profile" | "validate" | "diagnosticReuse">;
}

/** createSlideSdk の結果。ホストはこれを1つ受け取り、Editorの生成・描画・PPTX入出力をここから取る。 */
export type SlideSdk = ReturnType<typeof createSlideSdk>;

export function createSlideSdk(...plugins: SlideExtension[]) {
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
  function editorOptions(options: Omit<EditorOptions, "extensions" | "drawing"> = {}): EditorOptions {
    return { ...options, extensions: models, ...(drawing && { drawing }) };
  }
  return {
    extensions: models,
    customRenderers: renderers,
    /** Canvas など描画用の文書を表示するホストに、SDK と同じ検証・描画の設定を渡す。 */
    renderOptions,
    /**
     * Convert a document in either form to the stored form, and check it and its drawing view. Pass validate: false
     * when the result goes straight into an Editor created with editorOptions: the Editor checks both itself, and
     * checking a large document twice took about half of the time to open it.
     */
    storeDocument(view: DrawingDeck, options: { validate?: boolean } = {}): Deck {
      const document = store(view);
      if (options.validate === false) return document as Deck;
      const errors = [...validateDeck(document), ...validateView(resolve(document))];
      const error = errors.find((d) => d.severity === "error");
      if (error) throw new Error(error.message);
      return document as Deck;
    },
    /** Editor の部分クラスを使うホスト向けに、登録した拡張と描画の対応を含む Editor の設定を返す。 */
    editorOptions,
    createEditor(deck: Deck, options: Omit<EditorOptions, "extensions" | "drawing"> = {}) {
      return new Editor(deck, editorOptions(options));
    },
    renderSlide(deck: Deck, slideId: string, options: RenderOptions = {}) {
      const view = resolve(deck),
        slide = view.slides.find((s) => s.id === slideId);
      if (!slide) throw new Error(`Slide not found: ${slideId}`);
      return renderSlide(view, slide, renderOptions(options));
    },
    importPptx(bytes: Uint8Array, options: ImportOptions = {}) {
      const result = readPptx(bytes, { ...options, elementReaders: [...elementReaders, ...(options.elementReaders ?? [])] }, importProfile);
      return { ...result, deck: result.deck as Deck };
    },
    async exportPptx(deck: Deck, images: Record<string, Uint8Array> = {}, options: ExportOptions = {}, render: RenderOptions = {}) {
      const invalid = validateDeck(deck).find((d) => d.severity === "error");
      if (invalid) throw new Error(invalid.message);
      const view = resolve(deck);
      const writers = [...(exportProfile.writers ?? []), ...(options.graphicFrameWriters ?? [])];
      const needsImage = (el: ReturnType<typeof customElements>[number]) => {
        const renderer = renderers.get(el.extension),
          model = models.definition(el.extension);
        return (
          renderer?.version === el.dataVersion &&
          renderer.static &&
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
        ? await prepareCustomAssetSelection(view, images, renderOptions(render), "export", ids)
        : { deck: view, images, diagnostics: [] };
      const result = writePptx(
        prepared.deck,
        {
          ...options,
          extensions: models,
          elementWriters: [...elementWriters, ...(options.elementWriters ?? [])],
          groupFrameWriters: [...groupFrameWriters, ...(options.groupFrameWriters ?? [])],
          resolveAsset: (asset) => {
            const bytes = prepared.images[asset.id] ?? options.resolveAsset?.(asset);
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
