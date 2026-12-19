import {
  createEmptyDeck,
  createFrame,
  createImage,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextRun,
  type Deck,
  type Fill,
  type Frame,
  type Line,
  type MasterLayout,
  type OuterShadow,
  type Placeholder,
  type PresetGeometry,
  type SlideElement,
  type SlideMaster,
  type TextBody,
  validateDeck,
} from "@ptica/core/app-api";
import {
  connectorPathProps,
  copyJson,
  headerFooterElement,
  isLineGeometry,
  isPresetGeometry,
  resolvePageNumbers,
} from "@ptica/core/engine";
import { MAX_LENGTH_EMU } from "@ptica/drawingml";
import { isElbowPreset } from "../connector-preset.ts";
import { readCustomGeometry } from "../custom-geometry.ts";
import { PAGE_NUMBER_NS } from "../page-numbering.ts";
import { readSections } from "../sections.ts";
import { type ConnectorLink, connectorMarker, readConnectorPath, restoreConnectorRoutes } from "./connector-geometry.ts";
import { type ImportDiagnostic, PptxImportError, type Warn } from "./diagnostics.ts";
import { ElementReaders, type PptxElementReader } from "./element-readers.ts";
import {
  copyData,
  GraphicFrameReaders,
  type PptxDiagramBindingReader,
  type PptxGraphicFrameReader,
  partRelations,
  readDiagramBinding,
} from "./graphic-frames.ts";
import { a, bool, codePoints, nodes, number, p, placeholder, shapeTree } from "./helpers.ts";
import { PptxPackage } from "./index.ts";
import { type ImportLabels, importLabels } from "./labels.ts";
import type { ImportLimits } from "./limits.ts";
import { imageHeader } from "./media.ts";
import { readNotes } from "./notes.ts";
import { partKey } from "./paths.ts";
import { DIAGRAM_NS, DRAWING_TYPE, smartArtDrawing, smartArtShapes } from "./smartart.ts";
import { type OutlineDetails, related, Styles, strokesOpenPath } from "./styles.ts";
import { isSlideNumberBody, readText } from "./text.ts";
import { expandedName, NS, type XmlNode } from "./xml.ts";

/** 本文が日付のフィールド1つだけなら、自動の日付として保持する。文字と混ざるものは保存値の文字にする。 */
function autoDateField(body: XmlNode | undefined): { type: string } | undefined {
  const paragraphs = nodes(body).filter((n) => n.namespace === NS.drawing && n.name === "p");
  const runs = paragraphs.flatMap((para) => nodes(para).filter((n) => ["r", "br", "fld"].includes(n.name)));
  const type = runs[0]?.attributes.type;
  return paragraphs.length === 1 && runs.length === 1 && runs[0]!.name === "fld" && type && /^datetime(FigureOut|[0-9]{1,2})$/.test(type)
    ? { type }
    : undefined;
}

/** 各スライドの枠から文書の設定を推定する。最初に見つけた文字を、追加するスライドの既定にする。 */
function readHeaderFooter(deck: Deck): Deck["headerFooter"] {
  const first = (kind: "footer" | "date") =>
    deck.slides.map((slide) => headerFooterElement(slide, kind)).find((slot) => slot?.text?.paragraphs.some((p) => p.inlines.length));
  const text = (slot: ReturnType<typeof first>, limit: number) =>
    codePoints((slot?.text?.paragraphs[0]?.inlines ?? []).map((inline) => (inline.type === "text" ? inline.text : " ")).join(""), limit);
  const footer = first("footer"),
    date = first("date");
  if (!footer && !date) return undefined;
  return {
    footer: { enabled: !!footer, text: text(footer, 1024) },
    date: { enabled: !!date, mode: date?.dateField ? "auto" : "fixed", text: text(date, 256) },
  };
}

export interface ImportOptions {
  elementReaders?: readonly PptxElementReader[];
  limits?: Partial<ImportLimits>;
  graphicFrameReaders?: readonly PptxGraphicFrameReader[];
  /** Replaces the Japanese text that import writes into the document for unsupported content and missing names. */
  labels?: Partial<ImportLabels>;
}
export interface ImportResult {
  deck: Deck;
  images: Record<string, Uint8Array>;
  diagnostics: ImportDiagnostic[];
}

export interface PptxImportProfile {
  validateDocument?: (deck: Deck) => ReturnType<typeof validateDeck>;
  projectDrawing?: typeof import("../basic-drawing.ts").basicDrawing;
  readers?: readonly PptxGraphicFrameReader[];
  fallbackReaders?: readonly PptxGraphicFrameReader[];
  readerGroups?: readonly (readonly PptxGraphicFrameReader[])[];
  /** After the saved drawing of a diagram is grouped, matches the original diagram data to the children. */
  diagramBindingReader?: PptxDiagramBindingReader;
}
/** PPTXを解決済みの編集用文書へ変換する。I/O・画像の画素復号は利用側が行う。 */
export function readPptx(bytes: Uint8Array, options: ImportOptions, profile: PptxImportProfile): ImportResult {
  const labels = importLabels(options.labels);
  const elementsByName = new ElementReaders(options.elementReaders ?? []);
  const readers = new GraphicFrameReaders(options.graphicFrameReaders ?? [], [
    profile.fallbackReaders ?? [],
    profile.readers ?? [],
    ...(profile.readerGroups ?? []),
  ]);
  const pkg = new PptxPackage(bytes, options.limits, true);
  let deck = createEmptyDeck();
  const presentation = pkg.xml(pkg.presentationPart);
  deck.theme = new Styles(
    pkg,
    pkg.presentationPart,
    { ...presentation, name: "sld", children: [] },
    pkg.diagnostics.reporter({ part: pkg.presentationPart }),
    undefined,
    undefined,
    labels.themeName,
  ).theme;
  const numberingExtension = nodes(p(presentation, "extLst"))
    .flatMap((ext) => nodes(ext))
    .find((n) => n.namespace === PAGE_NUMBER_NS && n.name === "pageNumbering");
  const startNumber = number(presentation.attributes.firstSlideNum, 1, pkg.presentationPart);
  if (startNumber < 0 || startNumber > 9999)
    throw new PptxImportError("invalid-value", "The starting number must be from 0 to 9999.", pkg.presentationPart);
  if (numberingExtension) deck.pageNumbering = { enabled: bool(numberingExtension.attributes.enabled, true), start: startNumber };
  deck.slideSize = pkg.slideSize;
  if (presentation.attributes.strictFirstAndLastChars !== undefined)
    deck.strictFirstAndLastChars = bool(presentation.attributes.strictFirstAndLastChars, true);
  const images: Record<string, Uint8Array> = Object.create(null);
  const media = new Map<string, string>();
  let elementCount = 0,
    characters = 0;
  const consumeCharacters = (count: number, part: string) => {
    characters += count;
    if (characters > pkg.archive.limits.textCharacters)
      throw new PptxImportError("limit-exceeded", "The number of output characters exceeds the limit.", part);
  };
  const masters = new Map<string, SlideMaster>(),
    layouts = new Map<string, MasterLayout>();
  const originals = new Map<XmlNode, SlideElement>();
  const definitions: { part: string; layoutPart?: string; masterPart?: string }[] = [...pkg.relationships(pkg.presentationPart).values()]
    .filter((r) => !r.external && r.type === `${NS.relationships}/slideMaster`)
    .flatMap((master) => [
      ...[...pkg.relationships(master.target).values()]
        .filter((r) => !r.external && r.type === `${NS.relationships}/slideLayout`)
        .map((r) => ({ part: r.target, layoutPart: r.target })),
      { part: master.target, masterPart: master.target },
    ]);
  const entries = [...pkg.slides, ...definitions];
  for (const [slideIndex, entry] of entries.entries()) {
    const definition = "layoutPart" in entry || "masterPart" in entry;
    const layoutPart = "layoutPart" in entry ? entry.layoutPart : undefined;
    const masterPart = "masterPart" in entry ? entry.masterPart : undefined;
    if ((layoutPart && layouts.has(partKey(layoutPart))) || (masterPart && masters.has(partKey(masterPart)))) continue;
    const warn = pkg.diagnostics.reporter({ part: entry.part, ...(!definition ? { slideNumber: slideIndex + 1 } : {}) });
    const root = definition ? { ...pkg.xml(entry.part), name: "sld", children: [] } : pkg.readSlide(entry.part);
    const slideStyles = new Styles(pkg, entry.part, root, warn, layoutPart, masterPart, labels.themeName);
    // 非表示スライドも番号を数える。
    if (!definition) slideStyles.slideNumber = startNumber + slideIndex;
    const slide = createSlide(`slide-${slideIndex + 1}`);
    const drawingIds = new Map<string, string>(),
      connectorLinks = new Map<string, ConnectorLink>(),
      warnFor = new Map<string, Warn>();
    let hasNumber = false;
    slideStyles.resolveImage = (part, rid, warn) => {
      const rel = rid ? pkg.relationships(part).get(rid) : undefined;
      if (!rel || rel.external || rel.type !== `${NS.relationships}/image` || !pkg.archive.has(rel.target)) {
        warn("missing-media", "No embedded image is available.", "missing");
        return undefined;
      }
      const key = partKey(rel.target);
      let assetId = media.get(key);
      if (!assetId) {
        const data = pkg.archive.read(rel.target);
        let header: ReturnType<typeof imageHeader>;
        try {
          header = imageHeader(data);
        } catch (error) {
          if (!(error instanceof PptxImportError)) throw error;
          warn(error.code, error.message, "missing");
          return undefined;
        }
        assetId = `image-${media.size + 1}`;
        deck.assets.push({ id: assetId, kind: "image", uri: `asset:${assetId}`, ...header });
        images[assetId] = data;
        media.set(key, assetId);
      }
      return assetId;
    };
    // Read after resolveImage is set, since a background can be an image fill.
    slide.background = slideStyles.background(root);
    /** PowerPointのSVGは代替画像と対で保存される。寸法はヘッダーを読める代替画像に合わせる。 */
    const vectorImage = (part: string, blip: XmlNode | undefined, rasterId: string, warn: Warn): string | undefined => {
      const svg = nodes(blip)
        .filter((n) => n.name === "extLst")
        .flatMap((list) => nodes(list))
        .flatMap((ext) => nodes(ext))
        .find((n) => n.name === "svgBlip");
      const rid = svg?.attributes[expandedName(NS.relationships, "embed")];
      if (!svg) return undefined;
      const rel = rid ? pkg.relationships(part).get(rid) : undefined;
      if (!rel || rel.external || !pkg.archive.has(rel.target)) {
        warn("missing-media", "Used the fallback image because the SVG image is missing.", "approximated");
        return undefined;
      }
      const key = partKey(rel.target);
      let assetId = media.get(key);
      if (!assetId) {
        const raster = deck.assets.find((asset) => asset.id === rasterId)!;
        assetId = `image-${media.size + 1}`;
        deck.assets.push({
          id: assetId,
          kind: "image",
          uri: `asset:${assetId}`,
          mimeType: "image/svg+xml",
          pixelWidth: raster.pixelWidth,
          pixelHeight: raster.pixelHeight,
        });
        images[assetId] = pkg.archive.read(rel.target);
        media.set(key, assetId);
      }
      return assetId;
    };
    const frameOf = (chain: XmlNode[], part: string): Frame | undefined => {
      const n = (value: string | undefined, fallback = 0) => number(value, fallback, part);
      const transforms = chain
        .map((s) => a(p(s, s.name === "grpSp" ? "grpSpPr" : "spPr"), "xfrm") ?? p(s, "xfrm"))
        .filter((x): x is XmlNode => !!x);
      const attributes = Object.assign({}, ...transforms.map((t) => t.attributes)) as Record<string, string>;
      const off = transforms.map((t) => a(t, "off")).findLast(Boolean);
      const extents = transforms.map((t) => a(t, "ext")).filter((x): x is XmlNode => !!x);
      // PowerPointが補った0×0のプレースホルダー寸法は親の枠を使う。通常図形や線の0寸法は保持する。
      const ext = chain.some((s) => placeholder(s))
        ? (extents.findLast((e) => n(e.attributes.cx) !== 0 || n(e.attributes.cy) !== 0) ?? extents.at(-1))
        : extents.at(-1);
      if (!off || !ext) return undefined;
      return {
        ...createFrame(n(off.attributes.x), n(off.attributes.y), n(ext.attributes.cx), n(ext.attributes.cy)),
        rot: ((n(attributes.rot) % 21600000) + 21600000) % 21600000,
        flipH: bool(attributes.flipH),
        flipV: bool(attributes.flipV),
      };
    };
    const fallback = (id: string, name: string, frame: Frame, text: string): SlideElement =>
      createShape(id, "rect", frame, {
        name,
        textBox: true,
        fill: { kind: "solid", color: { kind: "rgb", value: "F4F4F4" } },
        text: createTextBody([createParagraph([createTextRun(text, { size: 1400, color: { kind: "rgb", value: "666666" } })])]),
      });
    const consumeText = (text: TextBody, part: string) => {
      for (const para of text.paragraphs)
        for (const inline of para.inlines) if (inline.type === "text") consumeCharacters(inline.text.length, part);
    };
    interface Transform {
      x: number;
      y: number;
      sx: number;
      sy: number;
    }
    const convert = (
      node: XmlNode,
      part: string,
      transform: Transform = { x: 0, y: 0, sx: 1, sy: 1 },
      inherit = true,
      groupFill?: Fill,
      nested = false,
    ): SlideElement | undefined => {
      if (node.namespace === NS.presentation && ["nvGrpSpPr", "grpSpPr", "extLst"].includes(node.name)) return undefined;
      if (++elementCount > pkg.archive.limits.elements)
        throw new PptxImportError("limit-exceeded", "The number of output elements exceeds the limit.", part);
      const id = `element-${elementCount}`;
      const n = (value: string | undefined, fallback = 0) => number(value, fallback, part);
      const nv = nodes(node).find((c) => c.namespace === NS.presentation && c.name.startsWith("nv"));
      const meta = p(nv, "cNvPr");
      if (meta?.attributes.id) drawingIds.set(id, meta.attributes.id);
      const name = codePoints(meta?.attributes.name ?? node.name, 256);
      const warn = pkg.diagnostics.reporter({
        part,
        ...(!definition && slideStyles.slideNumber !== undefined ? { slideNumber: slideIndex + 1 } : {}),
        elementId: id,
      });
      warnFor.set(id, warn);
      const styles = slideStyles.reportingTo(part, warn);
      const chain = inherit
        ? styles
            .chain(node)
            .filter((n) => (styles.layoutPart ? partKey(part) !== partKey(styles.layoutPart) : true) || n !== styles.layout || n === node)
        : [node];
      // The model keeps neither links and actions on elements nor media playback. A clip keeps its poster image.
      if (a(meta, "hlinkClick") || a(meta, "hlinkHover")) warn("unsupported-action", "Omitted a link or action on an element.", "omitted");
      const media = p(nv, "nvPr");
      if (
        ["videoFile", "audioFile", "wavAudioFile", "quickTimeFile", "audioCd"].some((tag) => a(media, tag)) ||
        nodes(p(media, "extLst")).some((ext) => nodes(ext).some((c) => c.name === "media"))
      )
        warn("unsupported-media", "Imported a video or audio clip as its poster image.");
      const resolved = frameOf(chain, part);
      if (!resolved) warn("missing-frame", "Used a temporary frame because the element position could not be resolved.", "missing");
      const original = resolved ?? createFrame(0, 0, 914400, 914400);
      // Group coordinates can exceed document limits before the transform maps them to slide EMUs.
      const x = Math.round(transform.x + original.x * transform.sx);
      const y = Math.round(transform.y + original.y * transform.sy);
      const cx = Math.round(original.cx * transform.sx);
      const cy = Math.round(original.cy * transform.sy);
      const limit = MAX_LENGTH_EMU * 4;
      const frame = {
        ...original,
        x: Math.max(-limit, Math.min(limit, x)),
        y: Math.max(-limit, Math.min(limit, y)),
        cx: Math.max(0, Math.min(MAX_LENGTH_EMU, cx)),
        cy: Math.max(0, Math.min(MAX_LENGTH_EMU, cy)),
      };
      if (frame.x !== x || frame.y !== y || frame.cx !== cx || frame.cy !== cy)
        warn("invalid-frame", "Clamped an out-of-range element coordinate or dimension.");
      if (transform.sx !== transform.sy && frame.rot)
        warn("approximated-group-transform", "Approximated a combination of non-uniform scaling and rotation.");
      const ph = placeholder(node);
      const phType = ph?.attributes.type ?? (ph ? chain.map((item) => placeholder(item)?.attributes.type).findLast(Boolean) : undefined);
      const footerKind = phType === "ftr" ? "footer" : phType === "dt" ? "date" : undefined;
      const role =
        phType === "title" || phType === "ctrTitle" ? "title" : phType === "subTitle" ? "subtitle" : ph && !footerKind ? "body" : "none";
      const kind: Placeholder["kind"] =
        footerKind ??
        (phType === "title" || phType === "ctrTitle"
          ? "title"
          : phType === "sldNum"
            ? "slideNumber"
            : phType === "pic"
              ? "picture"
              : "body");
      // 原本は1つ上の階層（スライドならレイアウト、レイアウトならマスター）の入力枠に限る。レイアウトにない枠の
      // マスターの要素を原本にすると、Coreの検証で文書全体の取り込みが失敗する。継承する書式はchainで解決済み。
      const parentPart = part === styles.layoutPart ? styles.masterPart : styles.layoutPart;
      const source = chain
        .filter((n) => n !== node && styles.sourcePart(n) === parentPart)
        .map((n) => originals.get(n))
        .findLast((el) => el?.placeholder?.kind === kind);
      const slot = ph ? { placeholder: { kind, ...(source ? { sourceId: source.id } : {}) } } : {};
      const base = { id, name, frame, role, description: codePoints(meta?.attributes.descr ?? "", 4096), ...slot } as const;
      const ownBody = p(node, "txBody");
      const emptyBody = nodes(ownBody)
        .filter((n) => n.name === "p")
        .every((n) => nodes(n).every((r) => r.name === "pPr" || r.name === "endParaRPr"));
      const isNumber =
        !nested &&
        !hasNumber &&
        (isSlideNumberBody(ownBody) || (emptyBody && phType === "sldNum" && chain.some((n) => isSlideNumberBody(p(n, "txBody")))));
      if (bool(meta?.attributes.hidden) && !isNumber) warn("hidden-element", "Imported a hidden element as a visible element.");
      let shadow: OuterShadow | undefined;
      let fill: Fill = { kind: "none" },
        line: Line = { kind: "none" },
        outline: OutlineDetails = {};
      for (const item of chain) {
        const style = p(item, "style");
        const fr = a(style, "fillRef"),
          lr = a(style, "lnRef");
        if (fr) {
          const m = styles.matrix(fr);
          fill = m.node ? styles.fill({ ...m.node, children: [m.node] }, fill, m.color, groupFill) : { kind: "none" };
        }
        if (lr) {
          const m = styles.matrix(lr, true);
          line = m.node ? styles.line(m.node, line, m.color) : { kind: "none" };
          outline = styles.outlineDetails(m.node, m.node ? outline : {});
        }
        const properties = p(item, item.name === "grpSp" ? "grpSpPr" : "spPr");
        fill = styles.fill(properties, fill, undefined, groupFill, styles.sourcePart(item));
        line = styles.line(a(properties, "ln"), line);
        outline = styles.outlineDetails(a(properties, "ln"), outline);
        const effects = a(properties, "effectLst");
        if (effects) {
          shadow = undefined;
          for (const effect of nodes(effects)) {
            if (
              ["sp", "cxnSp", "pic"].includes(node.name) &&
              effect.name === "outerShdw" &&
              n(effect.attributes.sx, 100000) === 100000 &&
              n(effect.attributes.sy, 100000) === 100000 &&
              !n(effect.attributes.kx) &&
              !n(effect.attributes.ky)
            ) {
              const rawBlur = n(effect.attributes.blurRad);
              const rawDist = n(effect.attributes.dist);
              const blurRadius = Math.max(0, Math.min(MAX_LENGTH_EMU, rawBlur));
              const distance = Math.max(0, Math.min(MAX_LENGTH_EMU, rawDist));
              if (blurRadius !== rawBlur || distance !== rawDist)
                warn("invalid-effect", "Clamped an out-of-range outer shadow radius or distance.");
              shadow = {
                color: styles.color(effect),
                blurRadius,
                distance,
                angle: ((n(effect.attributes.dir) % 21600000) + 21600000) % 21600000,
                rotateWithShape: bool(effect.attributes.rotWithShape, true),
              };
            } else warn("unsupported-effects", "Omitted effects such as inner shadows and transformed shadows.", "omitted");
          }
        }
        if (a(properties, "scene3d") || a(properties, "sp3d")) warn("unsupported-effects", "Omitted 3-D effects.", "omitted");
      }
      if (line.kind === "solid") {
        const geometry = chain.map((s) => a(p(s, "spPr"), "prstGeom") ?? a(p(s, "spPr"), "custGeom")).findLast(Boolean);
        styles.reportOutline(outline, line, node.name === "cxnSp" || strokesOpenPath(geometry));
      }
      let shapeGeometry: ReturnType<typeof parseGeometry> | undefined, connectorGeometry: ReturnType<typeof parseGeometry> | undefined;
      let textResult: ReturnType<typeof parseText> | undefined;
      const reader = elementsByName.get(node);
      if (!reader) return unsupported();
      const opened = new Set<string>();
      try {
        const representation = reader(node, {
          id,
          name,
          get frame() {
            return { ...frame };
          },
          get fill() {
            return copyJson(fill);
          },
          get line() {
            return copyJson(line);
          },
          ...partRelations(pkg, part, opened),
          color: (parent) => styles.color(parent),
          labels,
          geometry: () => copyJson(geometryOf(node.name === "cxnSp").properties),
          text: () => copyJson(resolvedText().text ?? undefined),
          image: (rel) => styles.image(part, rel),
          warn,
        });
        if (!representation) return unsupported();
        if ("native" in representation) {
          const native = { shape, connector: () => shape(true), group, image, graphicFrame };
          return native[representation.native]();
        }
        return {
          type: "custom",
          ...base,
          extension: representation.extension,
          dataVersion: representation.dataVersion,
          data: copyData(representation.data, { part, consumeCharacters }),
          references: copyJson(representation.references ?? { assets: {}, elements: {} }),
        };
      } finally {
        for (const part of opened) pkg.releaseXml(part);
      }
      function group(): SlideElement | undefined {
        const xfrm = a(p(node, "grpSpPr"), "xfrm");
        const off = a(xfrm, "chOff"),
          ext = a(xfrm, "chExt");
        const cx = n(ext?.attributes.cx, original.cx),
          cy = n(ext?.attributes.cy, original.cy);
        if (cx <= 0 || cy <= 0) {
          warn("unsupported-group", "A group whose child extents are zero cannot be converted.", "missing");
          return fallback(id, name, frame, labels.unsupportedGroup);
        }
        const sx = frame.cx / cx,
          sy = frame.cy / cy;
        const childTransform = {
          x: frame.x - n(off?.attributes.x, original.x) * sx,
          y: frame.y - n(off?.attributes.y, original.y) * sy,
          sx,
          sy,
        };
        const children = nodes(node)
          .map((c) => convert(c, part, childTransform, false, fill, true))
          .filter((c): c is SlideElement => !!c);
        restoreConnectorRoutes(children, drawingIds, connectorLinks, warnFor);
        return children.length ? { type: "group", ...base, children } : undefined;
      }
      function image(): SlideElement | undefined {
        const blip = a(p(node, "blipFill"), "blip");
        const assetId = styles.image(part, blip?.attributes[expandedName(NS.relationships, "embed")]);
        if (!assetId) return fallback(id, name, frame, labels.unreadableImage);
        const image = createImage(id, assetId, frame, { ...base, line, ...(shadow ? { shadow } : {}) });
        const vectorAssetId = vectorImage(part, blip, assetId, warn);
        if (vectorAssetId) image.vectorAssetId = vectorAssetId;
        const pictureGeometry = chain.map((s) => a(p(s, "spPr"), "prstGeom")).findLast(Boolean);
        const pictureShape = pictureGeometry?.attributes.prst;
        if (chain.some((s) => a(p(s, "spPr"), "custGeom"))) warn("unsupported-geometry", "Omitted the freeform clip of the image.");
        else if (pictureShape && pictureShape !== "rect") {
          if (!isPresetGeometry(pictureShape) || isLineGeometry(pictureShape))
            warn("unsupported-geometry", "Omitted the clip shape of the image.");
          else {
            image.geometry = pictureShape;
            const guides = nodes(a(pictureGeometry, "avLst")).flatMap((guide) => {
              const formula = guide.attributes.fmla?.match(/^val (-?\d+)$/),
                name = guide.attributes.name;
              return formula && name && /^[a-z][a-zA-Z0-9]*$/.test(name) ? [[name, n(formula[1])] as const] : [];
            });
            if (guides.length) image.adjustments = Object.fromEntries(guides);
          }
        }
        const crop = a(p(node, "blipFill"), "srcRect")?.attributes;
        for (const [side, key] of [
          ["left", "l"],
          ["top", "t"],
          ["right", "r"],
          ["bottom", "b"],
        ] as const)
          image.crop[side] = n(crop?.[key]);
        if (
          Object.values(image.crop).some((v) => v < -2147483648 || v > 2147483647) ||
          image.crop.left + image.crop.right >= 100000 ||
          image.crop.top + image.crop.bottom >= 100000
        ) {
          image.crop = { left: 0, top: 0, right: 0, bottom: 0 };
          warn("unsupported-crop", "Removed a crop whose drawn width or height is not positive or that exceeds the percentage range.");
        }
        if (nodes(blip).some((c) => c.name !== "extLst") || a(p(node, "blipFill"), "tile"))
          warn("unsupported-image-effect", "Image effects and tiling are not supported.");
        return image;
      }
      function graphicFrame(): SlideElement | undefined {
        const data = a(a(node, "graphic"), "graphicData");
        if (data) {
          const result = readers.read(data, {
            base,
            original,
            pkg,
            part,
            styles,
            warn,
            fallback,
            labels,
            consumeText: (text) => consumeText(text, part),
            consumeCharacters,
            consumeCells(count) {
              elementCount += count;
              if (elementCount > pkg.archive.limits.elements)
                throw new PptxImportError("limit-exceeded", "The number of output elements exceeds the limit.", part);
            },
          });
          if (result) return result;
        }
        if (data?.attributes.uri === DIAGRAM_NS) {
          const cached = smartArtDrawing(pkg, part, data);
          if (!cached) {
            warn("unsupported-smartart", "Showing the SmartArt as a frame because its saved drawing cannot be resolved.", "missing");
            return fallback(id, name, frame, labels.unsupportedSmartArt);
          }
          const childTransform = { x: frame.x, y: frame.y, sx: transform.sx, sy: transform.sy };
          const normalized = { ...cached.tree, children: smartArtShapes(cached.tree, labels.smartArtText) };
          styles.registerSource(normalized, cached.part);
          const shapes = a(p(normalized, "grpSpPr"), "xfrm") ? [{ ...normalized, name: "grpSp" }] : nodes(normalized);
          const bindings = new Map<string, { shapeId?: string; textId?: string }>();
          const children = shapes
            .map((s) => {
              const result = convert(s, cached.part, childTransform, false, undefined, true);
              if (result?.type === "shape" && s.attributes.modelId) {
                const ids = bindings.get(s.attributes.modelId) ?? {};
                if (s.attributes.pticaSmartArtText) ids.textId = result.id;
                else ids.shapeId = result.id;
                bindings.set(s.attributes.modelId, ids);
              }
              return result;
            })
            .filter((s): s is SlideElement => !!s);
          if (children.length) {
            // Coreでは入力枠をグループにできない。解決済みの位置・本文を保持し、レイアウトへの追従だけ外す。
            const { placeholder: _, ...groupBase } = base;
            if (ph)
              warn(
                "smartart-placeholder-detached",
                "Converted the SmartArt placeholder to an ordinary group that no longer follows the layout placeholder.",
              );
            const binder = profile.diagramBindingReader;
            const binding = binder && readDiagramBinding(binder, data, pkg, part, bindings, children, consumeCharacters);
            if (!binding)
              warn("smartart-as-shapes", "Converted the saved SmartArt drawing to editable shapes. Automatic layout is not kept.");
            return { type: "group", ...groupBase, children, ...(binding ? { binding } : {}) };
          }
          warn("unsupported-smartart", "The saved SmartArt drawing has no shapes that can be shown.", "missing");
          return fallback(id, name, frame, labels.unsupportedSmartArt);
        }
        return unsupported();
      }
      function parseGeometry(connector: boolean) {
        const geometryDefinition = chain.map((s) => a(p(s, "spPr"), "prstGeom") ?? a(p(s, "spPr"), "custGeom")).findLast(Boolean);
        const geom = geometryDefinition?.name === "prstGeom" ? geometryDefinition : undefined;
        const customNode = geometryDefinition?.name === "custGeom" ? geometryDefinition : undefined;
        const route = connector ? readConnectorPath(customNode, frame) : undefined;
        const connectorPath = route?.path;
        const custom = customNode && !connectorPath ? readCustomGeometry(customNode, part) : undefined;
        if (customNode && !connectorPath && !custom)
          warn("unsupported-geometry", "Approximated an invalid or empty custom geometry as a rectangle.");
        let geometry = route?.auto
          ? "line"
          : connectorPath
            ? "bentConnector3"
            : custom
              ? "rect"
              : (geom?.attributes.prst ?? (connector ? "line" : "rect"));
        const unsupported = !isPresetGeometry(geometry);
        if (unsupported) {
          geometry = "rect";
          warn("unsupported-geometry", "Approximated an unsupported shape with its original frame and text.");
        }
        const adjustments: Record<string, number> = {};
        for (const guide of nodes(a(geom, "avLst"))) {
          const formula = guide.attributes.fmla?.match(/^val (-?\d+)$/),
            name = guide.attributes.name;
          if (formula && name && /^[a-z][a-zA-Z0-9]*$/.test(name)) adjustments[name] = n(formula[1]);
          else warn("unsupported-adjustment", "Omitted unsupported shape adjustment formulas.");
        }
        return {
          properties: { geometry: geometry as PresetGeometry, adjustments, ...(custom ? { customGeometry: custom } : {}) },
          auto: route?.auto,
          hasPreset: !!geom,
          unsupported,
          connectorPath,
        };
      }
      function geometryOf(connector: boolean) {
        if (connector) {
          connectorGeometry ??= parseGeometry(true);
          return connectorGeometry;
        }
        shapeGeometry ??= parseGeometry(false);
        return shapeGeometry;
      }
      function parseText() {
        const body = isNumber ? chain.map((n) => p(n, "txBody")).findLast(isSlideNumberBody) : ownBody;
        const dateField = footerKind === "date" ? autoDateField(body) : undefined;
        styles.dateFieldSlot = !!dateField;
        try {
          return {
            dateField,
            text: body ? readText(body, chain, styles, part, undefined, isNumber, pkg.contentType(part) === DRAWING_TYPE) : null,
          };
        } finally {
          styles.dateFieldSlot = false;
        }
      }
      function resolvedText() {
        textResult ??= parseText();
        return textResult;
      }
      function shape(connector = false): SlideElement | undefined {
        const marker = connectorMarker(meta);
        const { properties, hasPreset, unsupported, connectorPath, auto } = geometryOf(connector || marker?.attributes.mode === "freeform");
        const references = connector && p(nv, "cNvCxnSpPr");
        if (marker?.attributes.mode === "junction" && nv) connectorLinks.set(id, { references: nv, marker });
        if (references) {
          const attached = a(references, "stCxn") || a(references, "endCxn");
          if (
            auto ||
            (attached && (connectorPath || isLineGeometry(properties.geometry))) ||
            (hasPreset && isElbowPreset(properties.geometry) && marker)
          )
            connectorLinks.set(id, { references, marker });
        }
        const { text, dateField } = resolvedText();
        if (text) consumeText(text, part);
        const textBox =
          !properties.customGeometry &&
          (isNumber || bool(p(nv, "cNvSpPr")?.attributes.txBox) || (!!ph && !hasPreset) || (unsupported && !!text));
        const shape = createShape(id, textBox ? "rect" : properties.geometry, frame, {
          ...base,
          textBox,
          fill,
          line,
          text,
          adjustments: properties.adjustments,
          ...(auto && connectorPath && { routing: "auto", connectorPath }),
          ...(properties.customGeometry ? { customGeometry: properties.customGeometry } : {}),
          ...(shadow ? { shadow } : {}),
          ...(dateField ? { dateField } : {}),
        });
        if (connectorPath && marker?.attributes.mode === "freeform") {
          const original = marker.attributes.geometry;
          if (original === "line" && (auto || marker.attributes.routing === "elbow")) {
            shape.geometry = "line";
            shape.routing = auto ? "auto" : "elbow";
          } else if (original && isPresetGeometry(original) && isElbowPreset(original)) shape.geometry = original;
        }
        if (connectorPath?.points.every((p) => p.x >= 0 && p.y >= 0 && p.x <= connectorPath.width && p.y <= connectorPath.height)) {
          shape.connectorPath = connectorPath;
        } else if (connectorPath) {
          const points = connectorPath.points.map((p) => ({
            x: (p.x * frame.cx) / connectorPath.width,
            y: (p.y * frame.cy) / connectorPath.height,
          }));
          Object.assign(shape, connectorPathProps(shape, points, connectorPath.axis));
        }
        if (isNumber) {
          hasNumber = true;
          const extension = nodes(a(meta, "extLst"))
            .flatMap((ext) => nodes(ext))
            .find((n) => n.namespace === PAGE_NUMBER_NS && n.name === "pageNumber");
          // スライド自身の番号枠はマスターの挿入設定で隠さない。スライドの明示設定とhiddenは尊重する。
          const hf = (!definition && isSlideNumberBody(ownBody) ? [root] : [styles.master, styles.layout, root])
            .map((n) => p(n, "hf")?.attributes.sldNum)
            .findLast((v) => v !== undefined);
          shape.pageNumber = {
            visible:
              deck.pageNumbering?.enabled === false && extension
                ? bool(extension.attributes.visible, true)
                : !bool(meta?.attributes.hidden) && (phType !== "sldNum" || bool(hf, true)),
          };
          shape.role = "none";
          deck.pageNumbering ??= { enabled: true, start: startNumber };
        }
        if (unsupported && !text && fill.kind === "none" && line.kind === "none") return fallback(id, name, frame, labels.unsupportedShape);
        return shape;
      }
      function unsupported(): SlideElement {
        warn("unsupported-element", `Showing an unsupported element as a frame: ${node.name}`, "missing");
        return fallback(id, name, frame, labels.unsupportedElement);
      }
    };
    // マスター・レイアウトは最初に使うスライドの処理の中で変換する。そのスライドの番号を原本に焼き込まない。
    const slideNumber = slideStyles.slideNumber;
    slideStyles.slideNumber = undefined;
    for (const [part, xml, isMaster] of [
      [slideStyles.masterPart, slideStyles.master, true],
      [slideStyles.layoutPart, slideStyles.layout, false],
    ] as const) {
      if (!part || !xml) continue;
      const key = partKey(part);
      if ((isMaster ? masters : layouts).has(key)) continue;
      hasNumber = false;
      const elements: SlideElement[] = [];
      for (const node of nodes(shapeTree(xml))) {
        const el = convert(node, part, undefined, !isMaster);
        if (!el) continue;
        if (el.placeholder && el.type === "shape") {
          el.text ??= createTextBody([]);
          // 原本の案内文は本文ではない。既定書式だけ保持する。
          el.text = {
            ...el.text,
            paragraphs: el.text.paragraphs.map((p) => ({ ...p, endStyle: p.inlines[0]?.style ?? p.endStyle, inlines: [] })),
          };
          delete el.dateField;
        }
        originals.set(node, el);
        elements.push(el);
      }
      restoreConnectorRoutes(elements, drawingIds, connectorLinks, warnFor);
      const common = {
        name: codePoints(p(xml, "cSld")?.attributes.name, 120) || (isMaster ? labels.masterName : labels.layoutName),
        background: slideStyles
          .reportingTo(part, pkg.diagnostics.reporter({ part }))
          .background(xml, isMaster ? [xml] : [slideStyles.master, xml]),
        elements,
      };
      if (isMaster) masters.set(key, { id: `master-${masters.size + 1}`, ...common, theme: slideStyles.theme });
      else {
        const master = slideStyles.masterPart ? masters.get(partKey(slideStyles.masterPart)) : undefined;
        if (master && !elements.some((el) => el.type === "shape" && el.pageNumber)) {
          const number = master.elements.find((el) => el.type === "shape" && el.pageNumber);
          if (number?.type === "shape")
            elements.push({ ...number, id: `element-${++elementCount}`, placeholder: { kind: "slideNumber", sourceId: number.id } });
        }
        if (master)
          layouts.set(key, {
            id: `layout-${layouts.size + 1}`,
            masterId: master.id,
            ...common,
            ...(!bool(xml.attributes.showMasterSp, true) ? { hideMasterGraphics: true } : {}),
          });
        else pkg.diagnostics.add("missing-master", "Skipped a slide layout because its slide master was not found.", { part }, "omitted");
      }
    }
    slideStyles.slideNumber = slideNumber;
    if (definition) continue;
    const layout = slideStyles.layoutPart && layouts.get(partKey(slideStyles.layoutPart));
    if (layout) slide.masterLayoutId = layout.id;
    if (!bool(root.attributes.showMasterSp, true)) slide.hideMasterGraphics = true;
    hasNumber = false;
    const usedSources = new Set<string>();
    for (const node of nodes(shapeTree(root))) {
      const el = convert(node, entry.part);
      if (!el) continue;
      const sourceId = el.placeholder?.sourceId;
      if (sourceId) {
        // PowerPointでは同じidxの枠を複製できるが、Coreの編集用参照は1対1。本文と解決済み書式は両方残す。
        if (usedSources.has(sourceId)) {
          el.placeholder = { kind: el.placeholder!.kind };
          warnFor.get(el.id)!(
            "duplicate-placeholder-source",
            "Removed the source references of duplicate placeholders and kept their text and resolved formatting.",
          );
        } else usedSources.add(sourceId);
      }
      slide.elements.push(el);
    }
    restoreConnectorRoutes(slide.elements, drawingIds, connectorLinks, warnFor);
    // 枠の定義だけでは表示を有効にしない。明示したhfだけをスライドへの補完に使う。
    if (!hasNumber && layout && !slide.hideMasterGraphics && slideStyles.layout?.attributes.type !== "cust") {
      const slot = layout.elements.find((el) => el.type === "shape" && el.pageNumber);
      const hf = [slideStyles.master, slideStyles.layout, root].map((n) => p(n, "hf")?.attributes.sldNum).findLast((v) => v !== undefined);
      if (slot?.type === "shape")
        slide.elements.push({
          ...slot,
          id: `element-${++elementCount}`,
          placeholder: { kind: "slideNumber", sourceId: slot.id },
          pageNumber: { visible: bool(hf, false) && slot.pageNumber!.visible },
        });
    }
    if (!bool(root.attributes.show, true)) slide.hidden = true;
    if (p(root, "timing") || p(root, "transition")) warn("unsupported-animation", "Omitted animations and slide transitions.", "omitted");
    const notesPart = related(pkg, entry.part, "notesSlide");
    if (notesPart) {
      const notes = readNotes(pkg.xml(notesPart));
      consumeCharacters(notes.text.length, notesPart);
      slide.notes = notes.text;
      if (notes.formatted) warn("notes-formatting", "Omitted speaker notes formatting and imported only the text.", "omitted");
      pkg.releaseXml(notesPart);
    }
    deck.slides.push(slide);
    pkg.releaseXml(entry.part);
  }
  if (pkg.strict)
    pkg.diagnostics.add(
      "strict-format",
      "Read Strict namespaces and values as Transitional.",
      { part: pkg.presentationPart },
      "approximated",
    );
  if (masters.size) deck.masters = [...masters.values()];
  if (layouts.size) deck.masterLayouts = [...layouts.values()];
  const headerFooter = readHeaderFooter(deck);
  if (headerFooter) deck.headerFooter = headerFooter;
  const sections = readSections(pkg, presentation, deck);
  if (sections) deck.sections = sections;
  deck = resolvePageNumbers(deck);
  const projection = profile.projectDrawing?.(deck);
  if (projection) deck = projection.deck;
  const validation = (profile.validateDocument ?? validateDeck)(deck);
  const errors = validation.filter((d) => d.severity === "error");
  if (errors.length)
    throw new PptxImportError(
      "invalid-import-result",
      `The converted document does not satisfy the document model: ${errors
        .slice(0, 5)
        .map((d) => `${d.path.join(".")}: ${d.message}`)
        .join(" / ")}`,
    );
  const parts = { masters: [...masters.keys()], masterLayouts: [...layouts.keys()], slides: pkg.slides.map((entry) => entry.part) };
  for (const diagnostic of projection?.diagnostics ?? []) {
    const [surface, index] = diagnostic.path;
    const part =
      (surface === "masters" || surface === "masterLayouts" || surface === "slides") && typeof index === "number"
        ? parts[surface][index]
        : undefined;
    pkg.diagnostics.add(
      diagnostic.code,
      diagnostic.message,
      { part: part ?? pkg.presentationPart, ...(surface === "slides" && typeof index === "number" && { slideNumber: index + 1 }) },
      "approximated",
      diagnostic.path,
    );
  }
  for (const diagnostic of validation) {
    const index = diagnostic.path[0] === "slides" && typeof diagnostic.path[1] === "number" ? diagnostic.path[1] : undefined;
    const part = index !== undefined ? (pkg.slides[index]?.part ?? pkg.presentationPart) : pkg.presentationPart;
    pkg.diagnostics.add(
      diagnostic.code,
      diagnostic.message,
      { part, ...(index !== undefined ? { slideNumber: index + 1 } : {}) },
      "approximated",
      diagnostic.path,
    );
  }
  const locate = locator(deck, parts);
  return { deck, images, diagnostics: pkg.diagnostics.items.map(locate) };
}

/**
 * Locates diagnostics in the imported document: at the element that a diagnostic names, otherwise at the slide, master
 * or layout of its part. A diagnostic that a document check made keeps its own path.
 */
function locator(deck: Deck, parts: Record<"masters" | "masterLayouts" | "slides", string[]>) {
  const elements = new Map<string, (string | number)[]>();
  const visit = (list: readonly SlideElement[], path: (string | number)[]) => {
    for (const [i, el] of list.entries()) {
      elements.set(el.id, [...path, i]);
      if (el.type === "group") visit(el.children, [...path, i, "children"]);
    }
  };
  const surfaces = new Map<string, (string | number)[]>();
  for (const key of ["masters", "masterLayouts", "slides"] as const) {
    for (const [i, part] of parts[key].entries()) surfaces.set(partKey(part), [key, i]);
    deck[key]?.forEach((surface, i) => {
      visit(surface.elements, [key, i, "elements"]);
    });
  }
  return (diagnostic: ImportDiagnostic): ImportDiagnostic => {
    if (diagnostic.path.length) return diagnostic;
    const { elementId, ...source } = diagnostic.source;
    const path = elementId === undefined ? undefined : elements.get(elementId);
    // An element that the document does not keep, such as one of a skipped layout, is not named.
    return path ? { ...diagnostic, path } : { ...diagnostic, path: surfaces.get(partKey(source.part)) ?? [], source };
  };
}
