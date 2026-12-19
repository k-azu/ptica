import {
  type Bullet,
  type CustomElement,
  connectorPathPoints,
  createFrame,
  type Diagnostic,
  type Fill,
  type FontRef,
  type Frame,
  type GroupElement,
  type ImageElement,
  type Inline,
  type Line,
  type LineEnd,
  type OuterShadow,
  type Paragraph,
  type ShapeElement,
  type Slide,
  type SlideElement,
  type Spacing,
  sameJson,
  type TableBorder,
  type TableElement,
  type TextBody,
  type TextStyle,
  tableCellAt,
} from "@ptica/core/app-api";
import { groupFrame, isLineGeometry, presetConnection, shapeAdjustmentValues, shapeGeometry } from "@ptica/core/engine";
import { colorXml } from "./color.ts";
import { connectorGeometryXml } from "./connector-geometry.ts";
import { connectorExtension, isElbowPreset, nativeConnector, splitConnector } from "./connector-preset.ts";
import { customGeometryXml } from "./custom-geometry.ts";
import { PARAGRAPH_ALIGN, strikeXml, TAB_ALIGN, TEXT_ANCHOR, themeTypeface, UNDERLINE } from "./enums.ts";
import { writingElement } from "./errors.ts";
import type { GraphicFrameWriters, PptxGraphicData } from "./graphic-frames.ts";
import { REL, type Relationship } from "./package.ts";
import { type GuidScope, PAGE_NUMBER_EXT, PAGE_NUMBER_NS, scopedGuid } from "./page-numbering.ts";
import { SP_TREE_ROOT } from "./templates.ts";
import { attrs, escapeText, PML_NS, XML_DECL, xmlError } from "./xml.ts";

/** What every part of one export writes with. */
export interface PartWriters {
  /** The path of an image asset's media part, relative to the part that refers to it. */
  readonly mediaTarget: (assetId: string) => string;
  readonly diagnostics: Diagnostic[];
  readonly elements: ElementWriters;
  readonly frames: GraphicFrameWriters;
  /** The graphic frame of a group that an extension binds, or undefined to write the group's children. */
  group(group: GroupElement, ctx: SlideContext): PptxGraphicData | undefined;
}

/** What placeholders inherit from their master or layout, which they then leave out. */
export interface InheritedDesign {
  background: Fill;
  /** Element IDs to the elements of the master or layout that they inherit from. */
  elements: ReadonlyMap<string, SlideElement>;
}

/** One part that holds slide content: a slide, master or layout, or a drawing part of an extension. */
export interface PartOptions {
  readonly path: (string | number)[];
  readonly guidScope: { scope: GuidScope; index: number };
  /** The relationships of the part before its content adds its own, such as the one to its layout. */
  readonly rels: Relationship[];
  /** Element IDs to the p:ph of each placeholder. */
  readonly placeholders?: ReadonlyMap<string, string>;
  /** A master or layout, which writes the list styles of its placeholders. */
  readonly design?: boolean;
  /** false hides the slide numbers of a deck whose page numbering is off. */
  readonly pageNumbering?: boolean;
  readonly inherited?: InheritedDesign;
}

/** The state of writing one part, built complete for it. It allocates the part's relationships and shape IDs. */
export class SlideContext {
  readonly writers: PartWriters;
  readonly diagnostics: Diagnostic[];
  readonly path: (string | number)[];
  readonly guidScope: { scope: GuidScope; index: number };
  readonly rels: Relationship[];
  readonly placeholders: ReadonlyMap<string, string>;
  readonly design: boolean;
  readonly pageNumbering: boolean;
  readonly inherited: ReadonlyMap<string, SlideElement>;
  readonly inheritedBackground: Fill | undefined;
  private readonly geometries = new Map<string, ShapeElement>();
  private readonly drawingIds = new Map<string, number>();
  private nextDrawingId = 2; // 1 は spTree 自身
  private readonly linkRels = new Map<string, string>();

  constructor(writers: PartWriters, part: PartOptions) {
    this.writers = writers;
    this.diagnostics = writers.diagnostics;
    this.path = part.path;
    this.guidScope = part.guidScope;
    this.rels = [...part.rels];
    this.placeholders = part.placeholders ?? new Map();
    this.design = part.design ?? false;
    this.pageNumbering = part.pageNumbering ?? true;
    this.inherited = part.inherited?.elements ?? new Map();
    this.inheritedBackground = part.inherited?.background;
  }

  fieldGuid(drawingId: number): string {
    return scopedGuid(this.guidScope.scope, this.guidScope.index, drawingId);
  }

  allocateDrawingId(): number {
    return this.nextDrawingId++;
  }

  drawingId(key: string): number {
    let id = this.drawingIds.get(key);
    if (id === undefined) {
      id = this.allocateDrawingId();
      this.drawingIds.set(key, id);
    }
    return id;
  }

  register(el: SlideElement): void {
    this.drawingId(el.id);
    if (el.type === "shape") this.geometries.set(el.id, el);
  }
  connectionIndex(id: string, side: "top" | "left" | "bottom" | "right"): number {
    const shape = this.geometries.get(id);
    return shape ? presetConnection(shape, side).index : { top: 0, left: 1, bottom: 2, right: 3 }[side];
  }

  graphicData(el: CustomElement): PptxGraphicData {
    return this.writers.frames.write(el, (type, target) => this.addRel(type, target), this.diagnostics);
  }
  imageRel(assetId: string): string {
    return this.addRel(REL.image, this.writers.mediaTarget(assetId));
  }

  linkRel(url: string): string {
    let id = this.linkRels.get(url);
    if (!id) {
      id = this.addRel(REL.hyperlink, url, true);
      this.linkRels.set(url, id);
    }
    return id;
  }

  addRel(type: string, target: string, external = false): string {
    const id = `rId${this.rels.length + 1}`;
    this.rels.push(external ? { id, type, target, external } : { id, type, target });
    return id;
  }
}

export function slideXml(slide: Slide, ctx: SlideContext): string {
  return `${XML_DECL}<p:sld ${PML_NS}${attrs({ showMasterSp: slide.hideMasterGraphics ? false : undefined, show: slide.hidden ? false : undefined })}>${commonSlideXml(slide, ctx)}<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;
}

export function commonSlideXml(slide: { background: Fill; elements: SlideElement[]; name?: string }, ctx: SlideContext): string {
  const reserve = (elements: SlideElement[]) => {
    for (const el of elements) {
      ctx.register(el);
      if (el.type === "group") reserve(el.children);
    }
  };
  reserve(slide.elements);
  const elements = slide.elements.map((el, i) => elementXml(el, ctx, [...ctx.path, "elements", i])).join("");
  const background = sameJson(slide.background, ctx.inheritedBackground)
    ? ""
    : `<p:bg><p:bgPr>${fillXml(slide.background, ctx)}<a:effectLst/></p:bgPr></p:bg>`;
  return `<p:cSld${attrs({ name: slide.name })}>${background}<p:spTree>${SP_TREE_ROOT}${elements}</p:spTree></p:cSld>`;
}

type ElementKind = SlideElement["type"];
type ElementOf = { [K in ElementKind]: Extract<SlideElement, { type: K }> };
type ElementXml<K extends ElementKind> = (el: ElementOf[K], ctx: SlideContext, path: (string | number)[]) => string;
export interface PptxElementWriteContext {
  readonly drawingId: number;
  /** 同じ要素・パーツの標準XML。複数回取得しても関係・診断は一度だけ生成する。 */
  standard(): string;
  imageRel(assetId: string): string;
  linkRel(url: string): string;
}
type NativeElementKind = Exclude<ElementKind, "custom">;
/** 独自要素は拡張ID・版でgraphicFrameWritersに登録する。 */
export type PptxElementWriter = {
  [K in NativeElementKind]: { type: K; write(element: ElementOf[K], context: PptxElementWriteContext): string | undefined };
}[NativeElementKind];

export class ElementWriters {
  private readonly handlers: { [K in ElementKind]: ElementXml<K> } = {
    shape: shapeXml,
    image: imageXml,
    table: tableXml,
    group: groupXml,
    custom: (el, ctx) => graphicFrameXml(el, ctx, ctx.graphicData(el)),
  };
  private readonly overrides = new Map<ElementKind, (el: SlideElement, ctx: PptxElementWriteContext) => string | undefined>();
  constructor(writers: readonly PptxElementWriter[]) {
    for (const writer of writers) {
      if (this.overrides.has(writer.type)) throw new Error(`Duplicate element writer: ${writer.type}`);
      // 種類と引数の対応は公開型で検査し、呼び出し時も同じ種類をキーにする。
      this.overrides.set(writer.type, writer.write as (el: SlideElement, ctx: PptxElementWriteContext) => string | undefined);
    }
  }
  write<K extends ElementKind>(type: K, el: ElementOf[K], ctx: SlideContext, path: (string | number)[]) {
    const native = this.handlers[type],
      writer = this.overrides.get(type);
    if (!writer) return native(el, ctx, path);
    let xml: string | undefined;
    const standard = () => (xml ??= native(el, ctx, path));
    const context = {
      drawingId: ctx.drawingId(el.id),
      standard,
      imageRel: (id: string) => ctx.imageRel(id),
      linkRel: (url: string) => ctx.linkRel(url),
    };
    const written = writingElement(el, () => writer(el, context));
    if (written === undefined) return standard();
    const error = xmlError(written, true);
    if (!error) return written;
    ctx.diagnostics.push({
      severity: "warning",
      code: "invalid-element-xml",
      message: `Exported the standard XML of the element ${el.id} because its writer returned XML that is not well-formed: ${error}`,
      path,
    });
    return standard();
  }
}
function elementXml(el: SlideElement, ctx: SlideContext, path: (string | number)[]): string {
  return ctx.writers.elements.write(el.type, el, ctx, path);
}
function groupXml(el: GroupElement, ctx: SlideContext, path: (string | number)[]): string {
  const graphic = el.binding && ctx.writers.group(el, ctx);
  if (graphic) return graphicFrameXml(el, ctx, graphic);
  if (el.binding)
    ctx.diagnostics.push({
      severity: "warning",
      code: "group-binding-not-exported",
      message: "Exported the group extension as ordinary child shapes.",
      path,
    });
  const id = ctx.drawingId(el.id);
  const frame = groupFrame(el);
  const children = el.children.map((c, i) => elementXml(c, ctx, [...path, "children", i])).join("");
  // Use the parent coordinate system to avoid transforming child positions.
  const ch = `<a:chOff${attrs({ x: frame.x, y: frame.y })}/><a:chExt${attrs({ cx: frame.cx, cy: frame.cy })}/>`;
  return (
    "<p:grpSp>" +
    `<p:nvGrpSpPr>${cNvPr(id, el)}<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
    `<p:grpSpPr>${xfrmXml(frame, ch)}</p:grpSpPr>` +
    children +
    "</p:grpSp>"
  );
}

function graphicFrameXml(el: SlideElement, ctx: SlideContext, graphic: PptxGraphicData): string {
  const f = el.frame;
  return `<p:graphicFrame><p:nvGraphicFramePr>${cNvPr(ctx.drawingId(el.id), el)}<p:cNvGraphicFramePr/><p:nvPr>${ctx.placeholders.get(el.id) ?? ""}</p:nvPr></p:nvGraphicFramePr><p:xfrm${attrs({ rot: f.rot || undefined, flipH: f.flipH || undefined, flipV: f.flipV || undefined })}><a:off x="${f.x}" y="${f.y}"/><a:ext cx="${f.cx}" cy="${f.cy}"/></p:xfrm><a:graphic><a:graphicData${attrs({ uri: graphic.uri })}>${graphic.xml}</a:graphicData></a:graphic></p:graphicFrame>`;
}

function cNvPr(id: number, el: SlideElement, enabled = true, extension = ""): string {
  const slot = el.type === "shape" ? el.pageNumber : undefined;
  const props = attrs({
    id,
    name: el.name,
    descr: el.description || undefined,
    hidden: slot && (!enabled || !slot.visible) ? true : undefined,
  });
  if (slot && !enabled)
    extension += `<a:ext uri="${PAGE_NUMBER_EXT}"><cx:pageNumber xmlns:cx="${PAGE_NUMBER_NS}" visible="${slot.visible ? 1 : 0}"/></a:ext>`;
  return extension ? `<p:cNvPr${props}><a:extLst>${extension}</a:extLst></p:cNvPr>` : `<p:cNvPr${props}/>`;
}

function xfrmXml(f: Frame, children = ""): string {
  return (
    `<a:xfrm${attrs({ rot: f.rot || undefined, flipH: f.flipH || undefined, flipV: f.flipV || undefined })}>` +
    `<a:off${attrs({ x: f.x, y: f.y })}/><a:ext${attrs({ cx: f.cx, cy: f.cy })}/>${children}</a:xfrm>`
  );
}

type Junction = { id: number; idx: number };
function connectorXml(
  el: ShapeElement,
  ctx: SlideContext,
  id: number,
  sequence?: { chain: number; index: number; count: number },
  joints?: { start?: Junction; end?: Junction },
): string {
  // PowerPointはcxnSpのlineInvを修復時にスライドごと削除する。等価なline＋上下反転で保持する。
  const preset = nativeConnector(el);
  const geometry = preset?.geometry ?? (el.geometry === "lineInv" ? "line" : shapeGeometry(el));
  const frame = preset?.frame ?? (el.geometry === "lineInv" ? { ...el.frame, flipV: !el.frame.flipV } : el.frame);
  const connections = (["start", "end"] as const)
    .map((side) => {
      const joint = joints?.[side];
      if (joint) return `<a:${side === "start" ? "stCxn" : "endCxn"} id="${joint.id}" idx="${joint.idx}"/>`;
      const ref = el.connections?.[side];
      return ref
        ? `<a:${side === "start" ? "stCxn" : "endCxn"} id="${ctx.drawingId(ref.elementId)}" idx="${ctx.connectionIndex(ref.elementId, ref.side)}"/>`
        : "";
    })
    .join("");
  const connectorGuides = preset ? adjustmentGuides(preset) : adjustmentGuides(el);
  const routeXml = `<a:prstGeom prst="${geometry}"><a:avLst>${connectorGuides}</a:avLst></a:prstGeom>`;
  let mode: string | undefined;
  if (preset) mode = el.routing === "auto" ? "auto" : "manual";
  else if (el.geometry === "line" && el.routing === "elbow") mode = "fixed";
  else if (isElbowPreset(el.geometry)) mode = "preset";
  const original = sequence?.index === 0 && isElbowPreset(el.geometry) ? { base: el.geometry, axis: el.connectorPath!.axis } : {};
  const extension = mode ? connectorExtension({ mode, exact: preset?.exact, ...sequence, ...original }) : "";
  return `<p:cxnSp><p:nvCxnSpPr>${cNvPr(id, el, true, extension)}<p:cNvCxnSpPr>${connections}</p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr>${xfrmXml(frame)}${routeXml}${fillXml(el.fill, ctx)}${lineXml(el.line)}${shadowXml(el.shadow)}</p:spPr></p:cxnSp>`;
}

/** 分割点にも接続先を置く。片端が自由な線を並べるだけではPowerPointで図形を動かすと継ぎ目が離れる。 */
function splitConnectorXml(el: ShapeElement, ctx: SlideContext, id: number): string {
  const parts = splitConnector(el);
  const joints = parts.slice(1).map(() => ctx.allocateDrawingId());
  return parts
    .map((part, index) => {
      const points = connectorPathPoints(part);
      const port = (id: number, atStart: boolean) => {
        const tip = atStart ? points[0]! : points.at(-1)!;
        const near = atStart ? points[1]! : points.at(-2)!;
        const dx = near.x - tip.x,
          dy = near.y - tip.y;
        return { id, idx: Math.abs(dx) >= Math.abs(dy) ? (dx < 0 ? 1 : 3) : dy < 0 ? 0 : 2 };
      };
      const previous = joints[index - 1],
        next = joints[index];
      const xml = connectorXml(
        part,
        ctx,
        index ? ctx.allocateDrawingId() : id,
        { chain: id, index, count: parts.length },
        { ...(previous && { start: port(previous, true) }), ...(next && { end: port(next, false) }) },
      );
      if (!next) return xml;
      const tip = points.at(-1)!;
      const marker = connectorExtension({ mode: "junction", chain: id, index });
      return (
        xml +
        `<p:sp><p:nvSpPr>${cNvPr(next, { ...el, name: "コネクタの接続点", description: "" }, true, marker)}<p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrmXml(createFrame(Math.round(tip.x), Math.round(tip.y), 0, 0))}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr></p:sp>`
      );
    })
    .join("");
}

export function shapeXml(el: ShapeElement, ctx: SlideContext, path: (string | number)[]): string {
  const id = ctx.drawingId(el.id);
  if (isLineGeometry(el.geometry) && !el.text) {
    if (el.connectorPath && el.connectorPath.points.length > 6) {
      if (!el.connections?.start && !el.connections?.end) {
        // PowerPointはcxnSpのcustGeomを開けない。未接続の経路は調整ハンドル付きの自由図形として保存する。
        return `<p:sp><p:nvSpPr>${cNvPr(id, el, true, connectorExtension({ mode: "freeform", geometry: el.geometry, routing: el.routing }))}<p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrmXml(el.frame)}${connectorGeometryXml(el)}${fillXml(el.fill, ctx)}${lineXml(el.line)}${shadowXml(el.shadow)}</p:spPr></p:sp>`;
      }
      return splitConnectorXml(el, ctx, id);
    }
    return connectorXml(el, ctx, id);
  }
  const guides = adjustmentGuides(el);
  // プレースホルダーはテキストボックスにはできない（PowerPointの書き出しと同じく、グループ化を禁じる印を付ける）。
  const ph = ctx.placeholders.get(el.id);
  const nv = ph
    ? `<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr>${ph}</p:nvPr>`
    : `<p:cNvSpPr${attrs({ txBox: el.textBox || undefined })}/><p:nvPr/>`;
  const source = ctx.inherited.get(el.id);
  const inherited = source?.type === "shape" ? source : undefined;
  return (
    "<p:sp>" +
    `<p:nvSpPr>${cNvPr(id, el, ctx.pageNumbering)}${nv}</p:nvSpPr>` +
    `<p:spPr>${sameJson(el.frame, inherited?.frame) ? "" : xfrmXml(el.frame)}${el.customGeometry ? customGeometryXml(el.customGeometry, el.adjustments) : `<a:prstGeom prst="${el.geometry}"><a:avLst>${guides}</a:avLst></a:prstGeom>`}` +
    `${sameJson(el.fill, inherited?.fill) ? "" : fillXml(el.fill, ctx)}${sameJson(el.line, inherited?.line) ? "" : lineXml(el.line)}${shadowXml(el.shadow, Boolean(inherited?.shadow))}</p:spPr>` +
    (el.text
      ? textBodyXml(
          el.text,
          ctx,
          [...path, "text"],
          false,
          ph !== undefined,
          el.pageNumber
            ? { id: ctx.fieldGuid(id), type: "slidenum" }
            : el.dateField
              ? { id: ctx.fieldGuid(id), type: el.dateField.type }
              : undefined,
          inherited?.text ?? undefined,
        )
      : "") +
    "</p:sp>"
  );
}

function shadowXml(shadow: OuterShadow | undefined, clear = false): string {
  return shadow
    ? `<a:effectLst><a:outerShdw${attrs({ blurRad: shadow.blurRadius, dist: shadow.distance, dir: shadow.angle, algn: "tl", rotWithShape: shadow.rotateWithShape })}>${colorXml(shadow.color)}</a:outerShdw></a:effectLst>`
    : clear
      ? "<a:effectLst/>"
      : "";
}

const SVG_BLIP_EXT = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}";
const SVG_BLIP_NS = "http://schemas.microsoft.com/office/drawing/2016/SVG/main";

function srcRectXml(c: ImageElement["crop"]): string {
  return c.left || c.top || c.right || c.bottom
    ? `<a:srcRect${attrs({ l: c.left || undefined, t: c.top || undefined, r: c.right || undefined, b: c.bottom || undefined })}/>`
    : "";
}

/** 一部だけのavLstはPowerPointで修復対象になる。指定がある場合は全既定値を定義順で補う。 */
function adjustmentGuides(el: Pick<ShapeElement, "geometry" | "frame" | "adjustments"> & { routing?: ShapeElement["routing"] }): string {
  if (!Object.keys(el.adjustments).length) return "";
  return Object.entries({ ...shapeAdjustmentValues(el), ...el.adjustments })
    .map(([name, v]) => `<a:gd${attrs({ name, fmla: `val ${v}` })}/>`)
    .join("");
}

function imageXml(el: ImageElement, ctx: SlideContext): string {
  const id = ctx.drawingId(el.id);
  const rid = ctx.imageRel(el.assetId);
  const vector = el.vectorAssetId
    ? `<a:extLst><a:ext uri="${SVG_BLIP_EXT}"><asvg:svgBlip xmlns:asvg="${SVG_BLIP_NS}" r:embed="${ctx.imageRel(el.vectorAssetId)}"/></a:ext></a:extLst>`
    : "";
  const geometry = el.geometry ?? "rect";
  const adjustments =
    el.adjustments && Object.keys(el.adjustments).length ? adjustmentGuides({ ...el, geometry, adjustments: el.adjustments }) : "";
  return (
    "<p:pic>" +
    `<p:nvPicPr>${cNvPr(id, el)}<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr>${ctx.placeholders.get(el.id) ?? ""}</p:nvPr></p:nvPicPr>` +
    `<p:blipFill><a:blip r:embed="${rid}"${vector ? `>${vector}</a:blip>` : "/>"}${srcRectXml(el.crop)}<a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
    `<p:spPr>${sameJson(el.frame, ctx.inherited.get(el.id)?.frame) ? "" : xfrmXml(el.frame)}<a:prstGeom prst="${geometry}"><a:avLst>${adjustments}</a:avLst></a:prstGeom>${lineXml(el.line)}${shadowXml(el.shadow, Boolean(ctx.inherited.get(el.id)?.type === "image" && (ctx.inherited.get(el.id) as ImageElement).shadow))}</p:spPr>` +
    "</p:pic>"
  );
}

function tableBorderXml(tag: string, border: TableBorder): string {
  return (
    `<a:${tag}${attrs({ w: border.kind === "solid" ? border.width : undefined })}>` +
    (border.kind === "none" ? "<a:noFill/>" : `<a:solidFill>${colorXml(border.color)}</a:solidFill><a:prstDash val="${border.dash}"/>`) +
    `</a:${tag}>`
  );
}

function tableXml(table: TableElement, ctx: SlideContext, path: (string | number)[]): string {
  const rows = table.rows
    .map((r) => r.height)
    .map((height, row) => {
      const cells = table.columns
        .map((c) => c.width)
        .map((_, column) => {
          const cell = tableCellAt(table, row, column)!;
          const anchor = row === cell.row && column === cell.column;
          const body = anchor ? cell.text : { ...cell.text, paragraphs: [{ ...cell.text.paragraphs[0]!, inlines: [] }] };
          const insets = cell.text.insets;
          const borders = (
            [
              ["lnL", "left"],
              ["lnR", "right"],
              ["lnT", "top"],
              ["lnB", "bottom"],
            ] as const
          )
            .map(([tag, side]) => tableBorderXml(tag, cell.borders[side]))
            .join("");
          return (
            `<a:tc${attrs({
              rowSpan: row === cell.row && cell.rowSpan > 1 ? cell.rowSpan : undefined,
              gridSpan: column === cell.column && cell.columnSpan > 1 ? cell.columnSpan : undefined,
              hMerge: column !== cell.column || undefined,
              vMerge: row !== cell.row || undefined,
            })}>` +
            textBodyXml(body, ctx, [...path, "cells", table.cells.indexOf(cell), "text"], true) +
            `<a:tcPr${attrs({ marL: insets.left, marR: insets.right, marT: insets.top, marB: insets.bottom, anchor: TEXT_ANCHOR.xml(cell.text.anchor), vert: cell.text.vertical })}>${borders}${fillXml(cell.fill, ctx)}</a:tcPr></a:tc>`
          );
        })
        .join("");
      return `<a:tr h="${height}">${cells}</a:tr>`;
    })
    .join("");
  const f = table.frame;
  return (
    `<p:graphicFrame><p:nvGraphicFramePr>${cNvPr(ctx.drawingId(table.id), table)}<p:cNvGraphicFramePr/><p:nvPr>${ctx.placeholders.get(table.id) ?? ""}</p:nvPr></p:nvGraphicFramePr>` +
    `<p:xfrm><a:off${attrs({ x: f.x, y: f.y })}/><a:ext${attrs({ cx: f.cx, cy: f.cy })}/></p:xfrm>` +
    `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/>` +
    `<a:tblGrid>${table.columns
      .map((c) => c.width)
      .map((w) => `<a:gridCol w="${w}"/>`)
      .join("")}</a:tblGrid>${rows}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`
  );
}

// ---------------------------------------------------------------------------
// 色・塗り・線

function fillXml(fill: Fill, ctx: SlideContext): string {
  if (fill.kind === "image") {
    const tile = fill.tile;
    const mode = tile
      ? `<a:tile tx="${tile.x}" ty="${tile.y}" sx="${tile.scaleX}" sy="${tile.scaleY}" algn="${tile.alignment}" flip="${tile.flip}"/>`
      : "<a:stretch><a:fillRect/></a:stretch>";
    const alpha = fill.alpha === undefined ? "" : `<a:alphaModFix amt="${fill.alpha}"/>`;
    return `<a:blipFill rotWithShape="1"><a:blip r:embed="${ctx.imageRel(fill.assetId)}">${alpha}</a:blip>${srcRectXml(fill.crop)}${mode}</a:blipFill>`;
  }
  if (fill.kind === "gradient")
    return (
      `<a:gradFill rotWithShape="${fill.rotWithShape === false ? 0 : 1}"${fill.flip ? ` flip="${fill.flip}"` : ""}><a:gsLst>` +
      fill.stops
        .toSorted((a, b) => a.position - b.position)
        .map((stop) => `<a:gs pos="${stop.position}">${colorXml(stop.color)}</a:gs>`)
        .join("") +
      "</a:gsLst>" +
      (fill.path
        ? `<a:path path="${fill.path.kind}"><a:fillToRect l="${fill.path.focus.left}" t="${fill.path.focus.top}" r="${fill.path.focus.right}" b="${fill.path.focus.bottom}"/></a:path>`
        : `<a:lin ang="${fill.angle}" scaled="${fill.scaled ? 1 : 0}"/>`) +
      (fill.tileRect
        ? `<a:tileRect l="${fill.tileRect.left}" t="${fill.tileRect.top}" r="${fill.tileRect.right}" b="${fill.tileRect.bottom}"/>`
        : "<a:tileRect/>") +
      "</a:gradFill>"
    );
  if (fill.kind === "pattern")
    return `<a:pattFill prst="${fill.preset}"><a:fgClr>${colorXml(fill.foreground)}</a:fgClr><a:bgClr>${colorXml(fill.background)}</a:bgClr></a:pattFill>`;
  return fill.kind === "solid" ? `<a:solidFill>${colorXml(fill.color)}</a:solidFill>` : "<a:noFill/>";
}

function lineEndXml(tag: string, end: LineEnd): string {
  return `<a:${tag}${attrs({ type: end.type, w: end.width, len: end.length })}/>`;
}

function lineXml(line: Line): string {
  if (line.kind === "none") return "<a:ln><a:noFill/></a:ln>";
  return (
    `<a:ln${attrs({ w: line.width })}>` +
    `<a:solidFill>${colorXml(line.color)}</a:solidFill><a:prstDash val="${line.dash}"/>` +
    `${lineEndXml("headEnd", line.headEnd)}${lineEndXml("tailEnd", line.tailEnd)}` +
    "</a:ln>"
  );
}

// ---------------------------------------------------------------------------
// テキスト

/** 本文全体を1つのフィールドとして書く枠（ページ番号・自動の日付）。 */
interface TextField {
  id: string;
  type: string;
}

/** placeholder のときは、レイアウトの自動調整を継承しないよう「なし」も明示する。 */
export function textBodyXml(
  body: TextBody,
  ctx: SlideContext,
  path: (string | number)[],
  tableCell = false,
  placeholder = false,
  field?: TextField,
  inherited?: TextBody,
): string {
  const bodyPr = attrs({
    wrap: body.wrap ? "square" : "none",
    vert: tableCell ? undefined : (body.vertical ?? (inherited?.vertical && inherited.vertical !== "horz" ? "horz" : undefined)),
    spcFirstLastPara: body.paragraphSpacingAtEdges ?? (inherited?.paragraphSpacingAtEdges ? false : undefined),
    lIns: tableCell ? 0 : body.insets.left,
    tIns: tableCell ? 0 : body.insets.top,
    rIns: tableCell ? 0 : body.insets.right,
    bIns: tableCell ? 0 : body.insets.bottom,
    anchor: tableCell ? undefined : TEXT_ANCHOR.xml(body.anchor),
    rtlCol: false,
  });
  let autofit = placeholder ? "<a:noAutofit/>" : "";
  if (body.autofit.kind === "resizeShape") autofit = "<a:spAutoFit/>";
  else if (body.autofit.kind === "shrinkText") {
    autofit = `<a:normAutofit${attrs({ fontScale: body.autofit.fontScale, lnSpcReduction: body.autofit.lineSpacingReduction })}/>`;
    if (body.autofit.fontScale === undefined)
      ctx.diagnostics.push({
        severity: "warning",
        code: "autofit-not-computed",
        message: "Exported without measuring the text shrink ratio. PowerPoint may display the text differently.",
        path: [...path, "autofit"],
      });
  }
  const counters = new Map<number, string>();
  const paragraphs = body.paragraphs
    .map((p) => {
      for (const level of counters.keys()) if (level > p.level) counters.delete(level);
      let resolved = p;
      const source = inherited?.paragraphs.find((q) => q.level === p.level) ?? inherited?.paragraphs[0];
      if (p.bullet.kind === "number") {
        const first = counters.get(p.level) !== p.bullet.scheme;
        const restart =
          p.bullet.restart || (first && (p.bullet.startAt !== 1 || (source?.bullet.kind === "number" && source.bullet.startAt !== 1)));
        resolved = { ...p, bullet: { ...p.bullet, restart } };
        counters.set(p.level, p.bullet.scheme);
      } else counters.delete(p.level);
      return paragraphXml(resolved, ctx, field, source);
    })
    .join("");
  const tag = tableCell ? "a:txBody" : "p:txBody";
  const ownBody = sameJson({ ...body, paragraphs: [] }, inherited && { ...inherited, paragraphs: [] })
    ? "<a:bodyPr/>"
    : `<a:bodyPr${bodyPr}>${autofit}</a:bodyPr>`;
  const list = ctx.design ? `<a:lstStyle>${textListStyleXml(body.paragraphs, ctx, inherited?.paragraphs)}</a:lstStyle>` : "<a:lstStyle/>";
  return `<${tag}>${ownBody}${list}${paragraphs}</${tag}>`;
}

function spacingXml(tag: string, s: Spacing): string {
  return s.kind === "percent" ? `<a:${tag}><a:spcPct val="${s.value}"/></a:${tag}>` : `<a:${tag}><a:spcPts val="${s.value}"/></a:${tag}>`;
}

function bulletXml(b: Bullet, ctx: SlideContext): string {
  if (b.kind === "none") return "<a:buNone/>";
  const typeface = (b.kind === "char" || b.kind === "number") && b.font ? fontTypeface(b.font, "lt") : undefined;
  // PowerPointで既定の候補を選んで保存した実ファイルのフォント属性に合わせる。
  const fontAttributes =
    typeface?.toLowerCase() === "wingdings"
      ? { panose: "05000000000000000000", pitchFamily: "2", charset: "2" }
      : typeface?.toLowerCase() === "arial"
        ? { panose: "020B0604020202020204", pitchFamily: "34", charset: "0" }
        : {};
  const presentation =
    ((b.kind === "char" || b.kind === "number") && b.color ? `<a:buClr>${colorXml(b.color)}</a:buClr>` : "<a:buClrTx/>") +
    (b.sizePoints ? `<a:buSzPts val="${b.sizePoints}"/>` : `<a:buSzPct val="${b.size ?? 100000}"/>`) +
    (typeface ? `<a:buFont${attrs({ typeface, ...fontAttributes })}/>` : "<a:buFontTx/>");
  const marker =
    b.kind === "number"
      ? `<a:buAutoNum${attrs({ type: b.scheme, startAt: b.restart || (b.restart !== false && b.startAt !== 1) ? b.startAt : undefined })}/>`
      : b.kind === "image"
        ? `<a:buBlip><a:blip r:embed="${ctx.imageRel(b.assetId)}"/></a:buBlip>`
        : `<a:buChar${attrs({ char: typeface?.toLowerCase() === "wingdings" && b.char === "\uf06c" ? "l" : b.char })}/>`;
  return presentation + marker;
}

function paragraphPropertiesXml(tag: string, p: Paragraph, ctx: SlideContext, defaults: boolean, inherited?: Paragraph): string {
  const different = (key: keyof Paragraph) => !sameJson(p[key], inherited?.[key]);
  return (
    `<${tag}${attrs({
      latinLnBrk: different("latinLineBreak") ? (p.latinLineBreak ?? false) : undefined,
      marL: different("marginLeft") ? p.marginLeft : undefined,
      indent: different("indent") ? p.indent : undefined,
      lvl: tag === "a:pPr" ? p.level || undefined : undefined,
      defTabSz: p.defaultTabSize ?? (p.inlines.some((i) => i.type === "text" && i.text.includes("\t")) ? 457200 : undefined),
      algn: different("align") ? PARAGRAPH_ALIGN.xml(p.align) : undefined,
    })}>` +
    (different("lineSpacing") ? spacingXml("lnSpc", p.lineSpacing) : "") +
    (different("spaceBefore") ? spacingXml("spcBef", p.spaceBefore) : "") +
    (different("spaceAfter") ? spacingXml("spcAft", p.spaceAfter) : "") +
    (different("bullet") || !ctx.design ? bulletXml(p.bullet, ctx) : "") +
    (p.tabs || inherited?.tabs
      ? `<a:tabLst>${[...(p.tabs ?? [])]
          .sort((a, b) => a.position - b.position)
          .map((t) => `<a:tab pos="${t.position}" algn="${TAB_ALIGN.xml(t.align)}"/>`)
          .join("")}</a:tabLst>`
      : "") +
    (defaults ? rPrXml("a:defRPr", p.inlines[0]?.style ?? p.endStyle, ctx, inherited?.inlines[0]?.style ?? inherited?.endStyle) : "") +
    `</${tag}>`
  );
}

/** 段落の既定書式をマスターと入力枠で同じDrawingMLへ変換し、レイアウトは親との差分だけを持つ。 */
export function textListStyleXml(paragraphs: Paragraph[], ctx: SlideContext, inherited?: Paragraph[]): string {
  return Array.from({ length: 9 }, (_, level) => {
    const p = paragraphs.find((p) => p.level === level),
      source = inherited?.find((p) => p.level === level);
    return p && !sameJson(p, source) ? paragraphPropertiesXml(`a:lvl${level + 1}pPr`, p, ctx, true, source) : "";
  }).join("");
}

function paragraphXml(p: Paragraph, ctx: SlideContext, field?: TextField, inherited?: Paragraph): string {
  // 原本と同じ段落でも、箇条書きの種類とレベルは明示する。
  // buNoneまで省略すると、PowerPointが本文プレースホルダーに既定の箇条書きを適用する。
  const pPr =
    !ctx.design &&
    !p.inlines.some((i) => i.type === "text" && i.text.includes("\t")) &&
    sameJson({ ...p, inlines: [], endStyle: null }, inherited && { ...inherited, inlines: [], endStyle: null })
      ? `<a:pPr${attrs({ lvl: p.level || undefined })}>${bulletXml(p.bullet, ctx)}</a:pPr>`
      : paragraphPropertiesXml("a:pPr", p, ctx, ctx.design, inherited);
  const sourceStyle = inherited?.inlines[0]?.style ?? inherited?.endStyle;
  const inlines = field
    ? `<a:fld id="${field.id}" type="${field.type}">${rPrXml("a:rPr", p.inlines[0]?.style ?? p.endStyle, ctx, sourceStyle)}<a:t>${escapeText(p.inlines.map((i) => (i.type === "text" ? i.text : "")).join(""))}</a:t></a:fld>`
    : p.inlines.map((i) => inlineXml(i, ctx, sourceStyle)).join("");
  return `<a:p>${pPr}${inlines}${rPrXml("a:endParaRPr", p.endStyle, ctx, sourceStyle)}</a:p>`;
}

function inlineXml(inline: Inline, ctx: SlideContext, inherited?: TextStyle): string {
  if (inline.type === "break") return `<a:br>${rPrXml("a:rPr", inline.style, ctx, inherited)}</a:br>`;
  return `<a:r>${rPrXml("a:rPr", inline.style, ctx, inherited)}<a:t>${escapeText(inline.text)}</a:t></a:r>`;
}

function rPrXml(tag: string, s: TextStyle, ctx: SlideContext, inherited?: TextStyle): string {
  const value = <K extends keyof TextStyle>(key: K, result = s[key] as string | number | boolean) =>
    sameJson(s[key], inherited?.[key]) ? undefined : result;
  const attributes = attrs({
    lang: value("lang"),
    sz: value("size"),
    b: value("bold"),
    i: value("italic"),
    cap: s.caps !== undefined ? value("caps") : inherited?.caps && inherited.caps !== "none" ? "none" : undefined,
    u: value("underline", UNDERLINE.xml(s.underline)),
    strike: value("strike", strikeXml(s.strike)),
    baseline: value("baseline"),
    spc: value("characterSpacing"),
    kern: s.kerning ?? 1200,
  });
  // endParaRPr にはリンクを付けない。
  const link = s.link && tag === "a:rPr" ? `<a:hlinkClick r:id="${ctx.linkRel(s.link.url)}"/>` : "";
  return (
    `<${tag}${attributes}>` +
    (sameJson(s.color, inherited?.color) ? "" : `<a:solidFill>${colorXml(s.color)}</a:solidFill>`) +
    (sameJson(s.fonts.latin, inherited?.fonts.latin) ? "" : `<a:latin${attrs({ typeface: fontTypeface(s.fonts.latin, "lt") })}/>`) +
    (sameJson(s.fonts.eastAsian, inherited?.fonts.eastAsian)
      ? ""
      : `<a:ea${attrs({ typeface: fontTypeface(s.fonts.eastAsian, "ea") })}/>`) +
    link +
    `</${tag}>`
  );
}

function fontTypeface(font: FontRef, script: "lt" | "ea"): string {
  return font.kind === "name" ? font.value : themeTypeface(font.value, script);
}
