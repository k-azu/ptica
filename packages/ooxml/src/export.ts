import {
  checkFonts,
  customElements,
  type Deck,
  type Diagnostic,
  ExtensionRegistry,
  type FontCheckOptions,
  type ImageAsset,
  OperationError,
  type SlideElement,
  validateDeck,
} from "@ptica/core/app-api";
import { resolvePageNumbers } from "@ptica/core/engine";
import { writeZip, type ZipEntries } from "@ptica/zip";
import { strToU8 } from "fflate";
import { ElementLocator } from "./element-paths.ts";
import { DeckValidationError, writingElement } from "./errors.ts";
import { GraphicFrameWriters, type PptxDiagramGroupWriter, type PptxGraphicFrameWriter } from "./graphic-frames.ts";
import { documentLanguage } from "./language.ts";
import {
  customSlidePlaceholders,
  designLayoutXml,
  designMasterXml,
  designPlaceholders,
  inheritedDesign,
  layoutRels,
  masterRels,
} from "./masters.ts";
import { CONTENT_TYPE, PackageBuilder, type PartData, REL, type Relationship } from "./package.ts";
import {
  footerKinds,
  footerPlaceholders,
  LAYOUT_ORDER,
  type LayoutKind,
  layoutXml,
  masterPlaceholders,
  planPlaceholders,
} from "./placeholders.ts";
import { type PartWriters, SlideContext, slideXml } from "./slide.ts";
import {
  appPropsXml,
  corePropsXml,
  type DocumentProperties,
  MASTER_ID,
  notesMasterXml,
  notesSlideXml,
  presentationXml,
  presPropsXml,
  SP_TREE_ROOT,
  slideMasterXml,
  tableStylesXml,
  themeXml,
  viewPropsXml,
} from "./templates.ts";

export { DeckValidationError };

export interface ExportOptions {
  properties?: DocumentProperties;
  /** 画像アセットのバイト列を返す。uri の解決方法はSDKの利用者が決める。 */
  resolveAsset?: (asset: ImageAsset) => Uint8Array;
  /** 開く環境でフォントが置き換わる可能性の診断（checkFonts）の条件。false で診断しない。 */
  fonts?: FontCheckOptions | false;
}

export interface ExportResult<T> {
  data: T;
  /**
   * What the export wrote only with a caveat, such as an unsupported feature. Each path is a position in the exported
   * document, such as ["slides", 0, "elements", 2, "text"], also for an element inside a group or a custom element that
   * the export converted.
   */
  diagnostics: Diagnostic[];
}

const MEDIA_EXT = { "image/png": "png", "image/jpeg": "jpeg", "image/gif": "gif", "image/svg+xml": "svg" } as const;

function metadataDiagnostics(deck: Deck): Diagnostic[] {
  const out: Diagnostic[] = [];
  const check = (value: { metadata?: unknown }, path: (string | number)[]): void => {
    if (value.metadata !== undefined)
      out.push({
        severity: "warning",
        code: "metadata-not-exported",
        message: "PPTX export omits application metadata. Save a .ptica document to keep it.",
        path: [...path, "metadata"],
      });
  };
  const property = (extension: { extension: string } | undefined, path: (string | number)[]) => {
    if (extension)
      out.push({
        severity: "warning",
        code: "property-extension-not-exported",
        path,
        message: `Exported the fallback values of the format extension ${extension.extension} to PPTX.`,
      });
  };
  const elements = (list: SlideElement[], path: (string | number)[]): void => {
    for (const [i, el] of list.entries()) {
      const at = [...path, i];
      check(el, at);
      if (el.type === "shape" || el.type === "image") property(el.geometryExtension, [...at, "geometryExtension"]);
      if (el.type === "shape") property(el.fill.extension, [...at, "fill"]);
      if (el.type === "group") elements(el.children, [...at, "children"]);
      if (el.type === "table")
        for (const key of ["rows", "columns", "cells"] as const)
          el[key].forEach((item, j) => {
            check(item, [...at, key, j]);
            if ("fill" in item) property(item.fill.extension, [...at, key, j, "fill"]);
          });
    }
  };
  check(deck, []);
  deck.sections?.forEach((section, i) => {
    check(section, ["sections", i]);
  });
  for (const key of ["slides", "masters", "masterLayouts"] as const)
    deck[key]?.forEach((slide, i) => {
      if (key === "slides") check(slide as Deck["slides"][number], [key, i]);
      property(slide.background.extension, [key, i, "background"]);
      elements(slide.elements, [key, i, "elements"]);
    });
  return out;
}

export interface PptxExportProfile {
  validateDocument?: (deck: Deck) => Diagnostic[];
  validateDrawing?: (deck: Deck) => Diagnostic[];
  extensions?: ExtensionRegistry;
  writers?: readonly PptxGraphicFrameWriter[];
  groupWriter?: PptxDiagramGroupWriter;
}

/**
 * パッケージ内の各パーツを返す。テストや診断用。
 * Each diagnostic, also of a DeckValidationError, gives its position in deck, which is the document of the host.
 */
export function writeParts(deck: Deck, options: ExportOptions, profile: PptxExportProfile): ExportResult<Map<string, PartData>> {
  const locator = new ElementLocator(deck);
  try {
    return writeLocated(deck, options, profile, locator);
  } catch (error) {
    // A writer's failure names its element by ID, and the checks before conversion give positions in deck.
    if (!(error instanceof DeckValidationError)) throw error;
    const diagnostics = error.diagnostics.map((d) => locator.locate(d));
    throw new DeckValidationError(diagnostics, error.cause === undefined ? undefined : { cause: error.cause });
  }
}

/**
 * Writes the parts of deck. Converting custom elements moves elements in the document that it writes, so the
 * diagnostics of that document go through locator.
 */
function writeLocated(
  deck: Deck,
  options: ExportOptions,
  profile: PptxExportProfile,
  locator: ElementLocator,
): ExportResult<Map<string, PartData>> {
  const check = profile.validateDocument ?? validateDeck;
  // Converting custom elements validates the document that it returns, and the checks after it need the same result.
  let last: { deck: Deck; diagnostics: Diagnostic[] } | undefined;
  const validate = (document: Deck): Diagnostic[] => {
    if (last?.deck !== document) last = { deck: document, diagnostics: check(document) };
    return last.diagnostics;
  };
  const initialValidation = validate(deck);
  const initialErrors = initialValidation.filter((d) => d.severity === "error");
  if (initialErrors.length) throw new DeckValidationError(initialErrors);
  const extensionErrors = profile.extensions?.diagnostics(deck).filter((d) => d.severity === "error");
  if (extensionErrors?.length) throw new DeckValidationError(extensionErrors);
  const drawingErrors = profile.validateDrawing?.(deck);
  if (drawingErrors?.length) throw new DeckValidationError(drawingErrors);
  const metadataWarnings = metadataDiagnostics(deck);
  const pkg = new PackageBuilder();
  const lang = documentLanguage(deck);
  const frames = new GraphicFrameWriters(pkg, profile.writers ?? [], profile.groupWriter, lang);
  const custom = customElements(deck);
  const convertedElements = custom.filter((el) => !frames.has(el));
  const hasNativeConverter = (el: (typeof custom)[number]) => {
    const def = profile.extensions?.definition(el.extension);
    return def?.version === el.dataVersion && Boolean(def.toNative);
  };
  const nativeDiagnostics: Diagnostic[] = [];
  if (custom.length) {
    const unsupported = convertedElements.filter((element) => !hasNativeConverter(element));
    if (unsupported.length)
      throw new DeckValidationError(
        unsupported.map((element) => ({
          severity: "error",
          code: "unsupported-custom-export",
          message: `No converter for the custom element: ${element.extension}`,
          path: ["elements", element.id],
        })),
      );
    const converted = (profile.extensions ?? new ExtensionRegistry()).prepareForExport(
      deck,
      (el) => frames.has(el),
      validate,
      (element, run) => {
        const elements = writingElement(element, run);
        locator.replaced(element.id, elements);
        return elements;
      },
    );
    deck = converted.deck;
    nativeDiagnostics.push(...converted.diagnostics);
  }
  const validation = custom.length ? [...validate(deck), ...(profile.validateDrawing?.(deck) ?? [])] : initialValidation;
  const errors = validation.filter((d) => d.severity === "error");
  if (errors.length) throw new DeckValidationError(errors.map((d) => locator.locate(d, deck)));
  deck = resolvePageNumbers(deck);
  // Validation, the conversion and the font check give positions in the document that export writes.
  const located = (list: readonly Diagnostic[]) => list.map((d) => locator.locate(d, deck));
  const diagnostics: Diagnostic[] = [
    ...located(validation),
    ...metadataWarnings,
    ...located(
      convertedElements.map((el) => ({
        severity: "warning" as const,
        code: "custom-data-not-exported",
        message:
          "Exported the appearance of the custom element. Its custom data is not saved in the PPTX, and reimporting does not restore it.",
        path: ["elements", el.id],
      })),
    ),
    ...located(nativeDiagnostics),
    // Check the document that export writes, after it converts custom elements.
    ...located(options.fonts === false ? [] : checkFonts(deck, options.fonts)),
  ];
  if (deck.defaultMasterLayoutId)
    diagnostics.push({
      severity: "warning",
      code: "default-layout-not-exported",
      message: "The default layout for new slides is not saved in the PPTX. Each slide keeps its master and layout.",
      path: ["defaultMasterLayoutId"],
    });

  pkg.addRootRel({ id: "rId1", type: REL.officeDocument, target: "ppt/presentation.xml" });
  pkg.addRootRel({ id: "rId2", type: REL.coreProperties, target: "docProps/core.xml" });
  pkg.addRootRel({ id: "rId3", type: REL.extendedProperties, target: "docProps/app.xml" });

  // 使われている画像だけを、アセット1つにつき1回だけパッケージに入れる。
  const assets = new Map(deck.assets.map((a) => [a.id, a]));
  const media = new Map<string, string>();
  const mediaTarget = (assetId: string): string => {
    let name = media.get(assetId);
    if (!name) {
      const asset = assets.get(assetId);
      if (!asset) throw new OperationError("not-found", `The image asset for PPTX export is missing: ${assetId}`);
      if (!options.resolveAsset) throw new OperationError("missing-option", "Exporting images requires resolveAsset.");
      name = `image${media.size + 1}.${MEDIA_EXT[asset.mimeType]}`;
      pkg.addBinaryPart(`ppt/media/${name}`, options.resolveAsset(asset));
      media.set(assetId, name);
    }
    return `../media/${name}`;
  };

  // What the parts report as they are written.
  const written: Diagnostic[] = [];
  const slideParts = new Map(deck.slides.map(({ id }, i) => [id, `../slides/slide${i + 1}.xml`]));
  const writers: PartWriters = { frames, mediaTarget, slideTarget: (slideId) => slideParts.get(slideId), diagnostics: written };
  const fallbackMaster = !deck.masters?.length || deck.slides.some((s) => !s.masterLayoutId);
  const masterOffset = fallbackMaster ? 1 : 0;
  // マスターとレイアウトの数値IDは共通の空間を使い、自動生成するマスターも含めて範囲を分ける。
  const firstLayoutId = MASTER_ID + masterOffset + (deck.masters?.length ?? 0);
  const presRels: Relationship[] = [
    ...(fallbackMaster ? [{ id: "rId1", type: REL.slideMaster, target: "slideMasters/slideMaster1.xml" }] : []),
    { id: "rId2", type: REL.theme, target: "theme/theme1.xml" },
    { id: "rId3", type: REL.presProps, target: "presProps.xml" },
    { id: "rId4", type: REL.viewProps, target: "viewProps.xml" },
    { id: "rId5", type: REL.tableStyles, target: "tableStyles.xml" },
  ].map((rel, i) => ({ ...rel, id: `rId${i + 1}` }));
  let notesMasterRelId: string | undefined;
  if (deck.slides.some((slide) => slide.notes !== "")) {
    const themeNumber = (deck.masters?.length ?? 0) + 2;
    notesMasterRelId = `rId${presRels.length + 1}`;
    presRels.push({ id: notesMasterRelId, type: REL.notesMaster, target: "notesMasters/notesMaster1.xml" });
    pkg.addPart("ppt/notesMasters/notesMaster1.xml", CONTENT_TYPE.notesMaster, notesMasterXml(), [
      { id: "rId1", type: REL.theme, target: `../theme/theme${themeNumber}.xml` },
    ]);
    pkg.addPart(`ppt/theme/theme${themeNumber}.xml`, CONTENT_TYPE.theme, themeXml(deck.theme));
  }
  const plans = deck.slides.map((slide, i) =>
    slide.masterLayoutId
      ? { layout: "blank" as const, placeholders: customSlidePlaceholders(deck, slide) }
      : planPlaceholders(slide, ["slides", i], written),
  );
  // 使われたレイアウトだけを決まった順に出力する。役割のない文書は従来どおり白紙のレイアウト1つになる。
  const layouts = fallbackMaster ? LAYOUT_ORDER.filter((kind) => kind === "blank" || plans.some((plan) => plan.layout === kind)) : [];
  const layoutNumber = (kind: LayoutKind) => layouts.indexOf(kind) + 1;
  const masterRelIds = fallbackMaster ? ["rId1"] : [];
  for (const [i, master] of (deck.masters ?? []).entries()) {
    const rid = `rId${presRels.length + 1}`;
    presRels.push({ id: rid, type: REL.slideMaster, target: `slideMasters/slideMaster${i + 1 + masterOffset}.xml` });
    masterRelIds.push(rid);
    const numbers = (deck.masterLayouts ?? []).flatMap((l, j) => (l.masterId === master.id ? [layouts.length + j + 1] : []));
    const ctx = new SlideContext(writers, {
      path: ["masters", i],
      guidScope: { scope: "master", index: i },
      rels: masterRels(numbers, i + 2),
      placeholders: designPlaceholders(master),
      design: true,
    });
    pkg.addPart(
      `ppt/slideMasters/slideMaster${i + 1 + masterOffset}.xml`,
      CONTENT_TYPE.slideMaster,
      designMasterXml(master, ctx, numbers, firstLayoutId),
      ctx.rels,
    );
  }
  // 配色が同じでもマスター間ではテーマパーツを共有しない。PowerPointの修復を避ける。
  for (const [i, master] of (deck.masters ?? []).entries())
    pkg.addPart(`ppt/theme/theme${i + 2}.xml`, CONTENT_TYPE.theme, themeXml(master.theme ?? deck.theme));
  for (const [i, layout] of (deck.masterLayouts ?? []).entries()) {
    const masterIndex = deck.masters!.findIndex((m) => m.id === layout.masterId);
    const master = deck.masters![masterIndex]!;
    const ctx = new SlideContext(writers, {
      path: ["masterLayouts", i],
      guidScope: { scope: "layout", index: i },
      rels: layoutRels(masterIndex + 1 + masterOffset),
      placeholders: designPlaceholders(layout, master),
      design: true,
      inherited: inheritedDesign(layout.elements, master),
    });
    pkg.addPart(
      `ppt/slideLayouts/slideLayout${layouts.length + i + 1}.xml`,
      CONTENT_TYPE.slideLayout,
      designLayoutXml(layout, ctx),
      ctx.rels,
    );
  }
  const slideRelIds: string[] = [];
  deck.slides.forEach((slide, i) => {
    if (slide.layout)
      written.push({
        severity: "warning",
        code: "layout-not-exported",
        message: "Layout constraints are not saved in the PPTX. Elements are exported at their computed positions and sizes.",
        path: ["slides", i, "layout"],
      });
    const rid = `rId${presRels.length + 1}`;
    presRels.push({ id: rid, type: REL.slide, target: `slides/slide${i + 1}.xml` });
    slideRelIds.push(rid);
    const plan = plans[i]!;
    const customLayout = deck.masterLayouts?.find((l) => l.id === slide.masterLayoutId);
    const ctx = new SlideContext(writers, {
      path: ["slides", i],
      guidScope: { scope: "slide", index: i },
      rels: [
        {
          id: "rId1",
          type: REL.slideLayout,
          target: `../slideLayouts/slideLayout${slide.masterLayoutId ? layouts.length + deck.masterLayouts!.findIndex((l) => l.id === slide.masterLayoutId) + 1 : layoutNumber(plan.layout)}.xml`,
        },
      ],
      placeholders: plan.placeholders,
      pageNumbering: !!deck.pageNumbering?.enabled,
      ...(customLayout && { inherited: inheritedDesign(slide.elements, customLayout) }),
    });
    const xml = slideXml(slide, ctx);
    if (slide.notes !== "") {
      ctx.addRel(REL.notesSlide, `../notesSlides/notesSlide${i + 1}.xml`);
      pkg.addPart(`ppt/notesSlides/notesSlide${i + 1}.xml`, CONTENT_TYPE.notesSlide, notesSlideXml(slide.notes, lang), [
        { id: "rId1", type: REL.slide, target: `../slides/slide${i + 1}.xml` },
        { id: "rId2", type: REL.notesMaster, target: "../notesMasters/notesMaster1.xml" },
      ]);
    }
    pkg.addPart(`ppt/slides/slide${i + 1}.xml`, CONTENT_TYPE.slide, xml, ctx.rels);
  });

  pkg.addPart(
    "ppt/presentation.xml",
    CONTENT_TYPE.presentation,
    presentationXml(
      slideRelIds,
      deck.slideSize,
      notesMasterRelId,
      deck.pageNumbering,
      masterRelIds,
      deck.sections,
      deck.slides.map((s) => s.id),
      deck.strictFirstAndLastChars,
    ),
    presRels,
  );
  // フッター・日付は使うときだけ原本に置く。PowerPointのヘッダーとフッターの設定が枠を認識するのに要る。
  const footers = footerKinds(deck.slides.filter((slide) => !slide.masterLayoutId));
  const master = slideMasterXml(
    layouts.length,
    (layouts.length > 1 ? masterPlaceholders(deck.slideSize, lang) : "") + footerPlaceholders(footers, deck.slideSize, lang),
    firstLayoutId,
  );
  if (fallbackMaster)
    pkg.addPart("ppt/slideMasters/slideMaster1.xml", CONTENT_TYPE.slideMaster, master, [
      ...layouts.map((_, i) => ({ id: `rId${i + 1}`, type: REL.slideLayout, target: `../slideLayouts/slideLayout${i + 1}.xml` })),
      { id: `rId${layouts.length + 1}`, type: REL.theme, target: "../theme/theme1.xml" },
    ]);
  for (const [i, kind] of layouts.entries()) {
    pkg.addPart(
      `ppt/slideLayouts/slideLayout${i + 1}.xml`,
      CONTENT_TYPE.slideLayout,
      layoutXml(kind, deck.slideSize, SP_TREE_ROOT, footers, lang),
      [{ id: "rId1", type: REL.slideMaster, target: "../slideMasters/slideMaster1.xml" }],
    );
  }
  pkg.addPart("ppt/theme/theme1.xml", CONTENT_TYPE.theme, themeXml(deck.theme));
  pkg.addPart("ppt/presProps.xml", CONTENT_TYPE.presProps, presPropsXml());
  pkg.addPart("ppt/viewProps.xml", CONTENT_TYPE.viewProps, viewPropsXml());
  pkg.addPart("ppt/tableStyles.xml", CONTENT_TYPE.tableStyles, tableStylesXml());
  pkg.addPart("docProps/core.xml", CONTENT_TYPE.coreProperties, corePropsXml(options.properties ?? {}));
  pkg.addPart("docProps/app.xml", CONTENT_TYPE.extendedProperties, appPropsXml(deck.slides.length));
  return { data: pkg.files(), diagnostics: [...diagnostics, ...located(written)] };
}

/**
 * ドキュメントをPPTXのバイト列に変換する。
 * 検証エラーがあれば DeckValidationError を投げる。未対応の機能などは diagnostics で返す。
 */
export function writePptx(deck: Deck, options: ExportOptions, profile: PptxExportProfile): ExportResult<Uint8Array> {
  const { data: parts, diagnostics } = writeParts(deck, options, profile);
  const files: ZipEntries = {};
  for (const [path, data] of parts) {
    // 画像（PNG・JPEG・GIF）と埋め込みのxlsxは圧縮済みなので、もう一度圧縮せずに格納する。
    // 大きな画像を含む文書で、出力時間の大半が縮まない再圧縮に使われていた。
    const level = typeof data === "string" ? 6 : 0;
    files[path] = [typeof data === "string" ? strToU8(data) : data, { level }];
  }
  return { data: writeZip(files), diagnostics };
}
