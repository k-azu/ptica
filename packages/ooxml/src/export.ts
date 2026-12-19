import {
  checkFonts,
  customElements,
  type Deck,
  type Diagnostic,
  ExtensionRegistry,
  type FontCheckOptions,
  type GroupElement,
  type ImageAsset,
  type ShapeElement,
  type SlideElement,
  type TextBody,
  validateDeck,
} from "@ptica/core/app-api";
import { resolvePageNumbers } from "@ptica/core/engine";
import { strToU8, type Zippable } from "fflate";
import { DeckValidationError, writingElement } from "./errors.ts";
import {
  GraphicFrameWriters,
  type PptxGraphicData,
  type PptxGraphicFrameWriter,
  type PptxGroupFrameWriter,
  writtenXml,
} from "./graphic-frames.ts";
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
import { CONTENT_TYPE, PackageBuilder, type PartData, REL, type Relationship, zipParts } from "./package.ts";
import {
  footerKinds,
  footerPlaceholders,
  LAYOUT_ORDER,
  type LayoutKind,
  layoutXml,
  masterPlaceholders,
  planPlaceholders,
} from "./placeholders.ts";
import { ElementWriters, type PartWriters, type PptxElementWriter, SlideContext, shapeXml, slideXml, textBodyXml } from "./slide.ts";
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
  elementWriters?: readonly PptxElementWriter[];
  extensions?: ExtensionRegistry;
  /** 拡張IDとデータ版が一致する要素をgraphicFrameとして直接出力する。 */
  graphicFrameWriters?: readonly PptxGraphicFrameWriter[];
  groupFrameWriters?: readonly PptxGroupFrameWriter[];
  properties?: DocumentProperties;
  /** 画像アセットのバイト列を返す。uri の解決方法はSDKの利用者が決める。 */
  resolveAsset?: (asset: ImageAsset) => Uint8Array;
  /** 開く環境でフォントが置き換わる可能性の診断（checkFonts）の条件。false で診断しない。 */
  fonts?: FontCheckOptions | false;
}

export interface ExportResult<T> {
  data: T;
  /** 出力はできたが注意が必要な点（未対応の機能など）。 */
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

/** 同じ図形・本文を複数のXMLパーツに書くための描画口。関連付けは出力側が所有する。 */
export interface DrawingXml {
  shape(element: ShapeElement, path: (string | number)[]): string;
  text(body: TextBody, path: (string | number)[]): string;
}
export type DrawingPartsWriter = <K extends string>(
  parts: readonly { key: K; directory: string; nameHint: string; relation: string; contentType: string; usesDrawing?: boolean }[],
  render: (id: (key: K) => string, drawing: DrawingXml) => { parts: Record<K, string>; graphic: PptxGraphicData },
) => PptxGraphicData;

export interface PptxDiagramGroupWriter {
  extension: string;
  dataVersion: number;
  write(group: GroupElement, parts: DrawingPartsWriter): PptxGraphicData;
}

export interface PptxExportProfile {
  validateDocument?: (deck: Deck) => Diagnostic[];
  validateDrawing?: (deck: Deck) => Diagnostic[];
  extensions?: ExtensionRegistry;
  writers?: readonly PptxGraphicFrameWriter[];
  groupWriter?: PptxDiagramGroupWriter;
}

/** A writer of the groups that one extension binds. */
interface GroupWriter {
  dataVersion: number;
  write(group: GroupElement, ctx: SlideContext): PptxGraphicData;
}

/**
 * The writers of one export, read once from both places that writers come from: the extension profile and the host's
 * options. A writer in the options replaces the profile's writer for the same extension.
 */
function exportWriters(pkg: PackageBuilder, options: ExportOptions, profile: PptxExportProfile, lang: string) {
  const registered = options.graphicFrameWriters ?? [];
  const frames = new GraphicFrameWriters(
    pkg,
    [...(profile.writers ?? []).filter((standard) => !registered.some((writer) => writer.extension === standard.extension)), ...registered],
    lang,
  );
  const elements = new ElementWriters(options.elementWriters ?? []);
  const groups = new Map<string, GroupWriter>();
  if (profile.groupWriter) groups.set(profile.groupWriter.extension, drawingGroupWriter(profile.groupWriter, pkg, frames));
  const own = new Set<string>();
  for (const writer of options.groupFrameWriters ?? []) {
    if (own.has(writer.extension)) throw new Error(`Duplicate group writer: ${writer.extension}`);
    own.add(writer.extension);
    groups.set(writer.extension, {
      dataVersion: writer.dataVersion,
      write(group, ctx) {
        const graphic = writer.write(
          group,
          frames.context(group, (type, target) => ctx.addRel(type, target), ctx.diagnostics),
        );
        writtenXml(graphic.xml, true);
        return graphic;
      },
    });
  }
  return {
    frames,
    elements,
    group(group: GroupElement, ctx: SlideContext): PptxGraphicData | undefined {
      const binding = group.binding!;
      const writer = groups.get(binding.extension);
      return writer?.dataVersion === binding.dataVersion ? writingElement(group, () => writer.write(group, ctx)) : undefined;
    },
  };
}

/** Writes a diagram group as parts whose shapes and text use the same drawing XML as slides. */
function drawingGroupWriter(writer: PptxDiagramGroupWriter, pkg: PackageBuilder, frames: GraphicFrameWriters): GroupWriter {
  let drawings = 0;
  return {
    dataVersion: writer.dataVersion,
    write: (group, ctx) =>
      writer.write(group, (parts, render) => {
        const targets = parts.map((part) => {
          const path = frames.allocatePartName({ ...part, extension: "xml" });
          return { part, path, id: ctx.addRel(part.relation, `../${path}`) };
        });
        const drawing = new SlideContext(ctx.writers, {
          path: ["elements", group.id],
          guidScope: { scope: "drawing", index: drawings++ },
          rels: [],
        });
        const result = render(
          (key) => {
            const target = targets.find((t) => t.part.key === key);
            if (!target) throw new Error(`Unregistered drawing part: ${key}`);
            return target.id;
          },
          {
            shape: (el, path) => shapeXml(el, drawing, path),
            text: (body, path) => textBodyXml(body, drawing, path),
          },
        );
        for (const { part, path } of targets)
          pkg.addPart(`ppt/${path}`, part.contentType, writtenXml(result.parts[part.key], false), part.usesDrawing ? drawing.rels : []);
        writtenXml(result.graphic.xml, true);
        return result.graphic;
      }),
  };
}

/** パッケージ内の各パーツを返す。テストや診断用。 */
export function writeParts(deck: Deck, options: ExportOptions, profile: PptxExportProfile): ExportResult<Map<string, PartData>> {
  const validate = profile.validateDocument ?? validateDeck;
  const initialValidation = validate(deck);
  const initialErrors = initialValidation.filter((d) => d.severity === "error");
  if (initialErrors.length) throw new DeckValidationError(initialErrors);
  for (const registry of new Set([options.extensions, profile.extensions])) {
    const errors = registry?.diagnostics(deck).filter((d) => d.severity === "error");
    if (errors?.length) throw new DeckValidationError(errors);
  }
  const drawingErrors = profile.validateDrawing?.(deck);
  if (drawingErrors?.length) throw new DeckValidationError(drawingErrors);
  const metadataWarnings = metadataDiagnostics(deck);
  const pkg = new PackageBuilder();
  const lang = documentLanguage(deck);
  const hooks = exportWriters(pkg, options, profile, lang);
  const custom = customElements(deck);
  const definitionFor = (id: string) => options.extensions?.definition(id) ?? profile.extensions?.definition(id);
  const convertedElements = custom.filter((el) => !hooks.frames.has(el));
  const hasNativeConverter = (el: (typeof custom)[number]) => {
    const def = definitionFor(el.extension);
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
    const activeExtensions =
      options.extensions && profile.extensions && options.extensions !== profile.extensions
        ? new ExtensionRegistry({
            elements: [...new Set(custom.map((el) => el.extension))].flatMap((id) => {
              const def = definitionFor(id);
              return def ? [def] : [];
            }),
          })
        : (options.extensions ?? profile.extensions ?? new ExtensionRegistry());
    const converted = activeExtensions.prepareForExport(deck, (el) => hooks.frames.has(el), validate, writingElement);
    deck = converted.deck;
    nativeDiagnostics.push(...converted.diagnostics);
  }
  const validation = custom.length ? [...validate(deck), ...(profile.validateDrawing?.(deck) ?? [])] : initialValidation;
  const errors = validation.filter((d) => d.severity === "error");
  if (errors.length) throw new DeckValidationError(errors);
  deck = resolvePageNumbers(deck);
  const diagnostics: Diagnostic[] = [
    ...validation,
    ...metadataWarnings,
    ...convertedElements.map((el) => ({
      severity: "warning" as const,
      code: "custom-data-not-exported",
      message:
        "Exported the appearance of the custom element. Its custom data is not saved in the PPTX, and reimporting does not restore it.",
      path: ["elements", el.id],
    })),
    ...nativeDiagnostics,
    // 独自要素を変換した後の、実際に書き出す文書で調べる。
    ...(options.fonts === false ? [] : checkFonts(deck, options.fonts)),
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
      if (!asset) throw new Error(`The image asset for PPTX export is missing: ${assetId}`);
      if (!options.resolveAsset) throw new Error("Exporting images requires resolveAsset.");
      name = `image${media.size + 1}.${MEDIA_EXT[asset.mimeType]}`;
      pkg.addBinaryPart(`ppt/media/${name}`, options.resolveAsset(asset));
      media.set(assetId, name);
    }
    return `../media/${name}`;
  };

  const writers: PartWriters = { ...hooks, mediaTarget, diagnostics };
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
      : planPlaceholders(slide, ["slides", i], diagnostics),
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
      diagnostics.push({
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
  return { data: pkg.files(), diagnostics };
}

/**
 * ドキュメントをPPTXのバイト列に変換する。
 * 検証エラーがあれば DeckValidationError を投げる。未対応の機能などは diagnostics で返す。
 */
export function writePptx(deck: Deck, options: ExportOptions, profile: PptxExportProfile): ExportResult<Uint8Array> {
  const { data: parts, diagnostics } = writeParts(deck, options, profile);
  const files: Zippable = {};
  for (const [path, data] of parts) {
    // 画像（PNG・JPEG・GIF）と埋め込みのxlsxは圧縮済みなので、もう一度圧縮せずに格納する。
    // 大きな画像を含む文書で、出力時間の大半が縮まない再圧縮に使われていた。
    const level = typeof data === "string" ? 6 : 0;
    files[path] = [typeof data === "string" ? strToU8(data) : data, { level }];
  }
  return { data: zipParts(files), diagnostics };
}
