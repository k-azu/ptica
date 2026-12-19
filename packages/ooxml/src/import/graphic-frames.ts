import type { Color, Frame, GroupBinding, JsonValue, SlideElement, TextBody } from "@ptica/core/app-api";
import { type ImportCode, type ImportDiagnostic, PptxImportError } from "./diagnostics.ts";
import { a } from "./helpers.ts";
import type { PptxPackage } from "./index.ts";
import type { ImportLabels } from "./labels.ts";
import type { Styles } from "./styles.ts";
import { readTable } from "./table.ts";
import type { XmlNode } from "./xml.ts";

/** パーツ名を指定する操作は公開せず、所有するパーツの内部関係だけをたどる。 */
export interface PptxPartRelations {
  related(id: string, relationshipType: string, contentType: string): PptxReadPart | undefined;
}
export interface PptxReadPart extends PptxPartRelations {
  bytes(): Uint8Array;
  xml(): XmlNode;
}
export interface PptxGraphicFrameReadContext extends PptxPartRelations {
  readonly frame: Readonly<Frame>;
  /** The text to write into the document for missing names, such as ImportLabels.seriesName for a chart series. */
  readonly labels: Readonly<ImportLabels>;
  /** 描画中の原本の色マップでDrawingMLの色を解決する。 */
  color(parent: XmlNode): Color;
  warn(code: ImportCode, message: string, action?: ImportDiagnostic["action"]): void;
}
export interface PptxGraphicFrameReader {
  uri: string;
  extension: string;
  dataVersion: number;
  frameConstraint?: "axisAligned";
  /** undefinedを返すと、そのURIの標準の取り込みを続ける。nullは独自要素のデータとして保持する。 */
  read(data: XmlNode, context: PptxGraphicFrameReadContext): JsonValue | undefined;
}

export interface PptxDiagramBindingContext extends PptxPartRelations {
  readonly modelNodes: ReadonlyMap<string, { readonly shapeId?: string; readonly textId?: string }>;
  readonly childIds: readonly string[];
}

export interface PptxDiagramBindingReader {
  extension: string;
  dataVersion: number;
  read(data: XmlNode, context: PptxDiagramBindingContext): Pick<GroupBinding, "data" | "elements"> | undefined;
}

export function readDiagramBinding(
  reader: PptxDiagramBindingReader,
  data: XmlNode,
  pkg: PptxPackage,
  owner: string,
  modelNodes: Map<string, { shapeId?: string; textId?: string }>,
  children: SlideElement[],
  consumeCharacters: FrameSource["consumeCharacters"],
) {
  const opened = new Set<string>();
  try {
    const result = reader.read(copyXml(data), {
      ...partRelations(pkg, owner, opened),
      modelNodes,
      childIds: children.map((child) => child.id),
    });
    if (!result) return undefined;
    return {
      extension: reader.extension,
      dataVersion: reader.dataVersion,
      data: copyData(result.data, { part: owner, consumeCharacters }),
      elements: { ...result.elements },
    };
  } finally {
    for (const part of opened) pkg.releaseXml(part);
  }
}
type Base = Pick<SlideElement, "id" | "name" | "description" | "role" | "frame" | "placeholder">;
interface FrameSource {
  base: Base;
  original: Frame;
  pkg: PptxPackage;
  part: string;
  styles: Styles;
  warn: PptxGraphicFrameReadContext["warn"];
  fallback(id: string, name: string, frame: Frame, text: string): SlideElement;
  labels: Readonly<ImportLabels>;
  consumeCells(count: number): void;
  consumeText(text: TextBody): void;
  consumeCharacters(count: number, part: string): void;
}
export type ReadFrame = (data: XmlNode, source: FrameSource) => SlideElement | undefined;

export function relatedTarget(pkg: PptxPackage, owner: string, id: string, type: string, contentType: string): string | undefined {
  const rel = pkg.relationships(owner).get(id);
  if (rel && !rel.external && rel.type === type && pkg.archive.has(rel.target) && pkg.contentType(rel.target) === contentType)
    return rel.target;
}

function copyXml(node: XmlNode): XmlNode {
  return {
    ...node,
    attributes: Object.assign(Object.create(null), node.attributes),
    children: node.children.map((child) => (typeof child === "string" ? child : copyXml(child))),
  };
}

function partRelations(pkg: PptxPackage, owner: string, opened: Set<string>): PptxPartRelations {
  return {
    related(id, type, contentType) {
      const part = relatedTarget(pkg, owner, id, type, contentType);
      if (!part) return undefined;
      return {
        ...partRelations(pkg, part, opened),
        bytes() {
          const limit = /[+/]xml$/i.test(contentType) ? pkg.archive.limits.xmlPartBytes : pkg.archive.limits.expandedBytes;
          return pkg.archive.read(part, limit).slice();
        },
        xml() {
          opened.add(part);
          return copyXml(pkg.xml(part));
        },
      };
    },
  };
}

/** 拡張が結果を再利用しても取り込み済みの文書を変更できないよう、文字数を検査しながら写す。 */
function copyData(value: JsonValue, source: Pick<FrameSource, "consumeCharacters" | "part">): JsonValue {
  if (Array.isArray(value)) return value.map((child) => copyData(child, source));
  if (value !== null && typeof value === "object")
    return Object.fromEntries(Object.entries(value).map(([key, child]) => [key, copyData(child, source)]));
  if (typeof value === "string") source.consumeCharacters(value.length, source.part);
  if (typeof value === "number" && !Number.isFinite(value))
    throw new PptxImportError("invalid-import-result", "Custom element numbers must be finite.", source.part);
  return value;
}

const tableReader: ReadFrame = (data, source) => {
  const table = a(data, "tbl");
  if (!table) return undefined;
  const { base } = source;
  const grid = readTable(table, base.frame, source.original, base.id, source.styles, source.part, source.consumeCells, source.consumeText);
  if (grid) return { type: "table", ...base, frame: { ...base.frame, cy: grid.rows.reduce((sum, row) => sum + row.height, 0) }, ...grid };
  source.warn(
    "unsupported-table",
    "Showing tables with more than 100 rows or columns, or with unsupported dimensions or transforms, as frames.",
    "missing",
  );
  return source.fallback(base.id, base.name, base.frame, source.labels.unsupportedTable);
};

export class GraphicFrameReaders {
  readonly #byUri = new Map<string, ReadFrame>([["http://schemas.openxmlformats.org/drawingml/2006/table", tableReader]]);
  /** Later lists take precedence. A reader that declines passes the frame to the reader of an earlier list. */
  constructor(lists: readonly (readonly PptxGraphicFrameReader[])[]) {
    const seen = new Set<string>();
    for (const list of lists) {
      seen.clear();
      for (const reader of list) {
        if (seen.has(reader.uri)) throw new PptxImportError("invalid-options", `Duplicate graphic frame reader URI: ${reader.uri}`);
        seen.add(reader.uri);
        const standard = this.#byUri.get(reader.uri);
        this.#byUri.set(reader.uri, (graphic, source) => {
          const opened = new Set<string>();
          try {
            const result = reader.read(copyXml(graphic), {
              frame: { ...source.base.frame },
              ...partRelations(source.pkg, source.part, opened),
              color: (parent) => source.styles.color(parent),
              labels: source.labels,
              warn: source.warn,
            });
            if (result === undefined) return standard?.(graphic, source);
            return {
              type: "custom",
              ...source.base,
              ...(reader.frameConstraint && {
                frameConstraint: reader.frameConstraint,
                frame: { ...source.base.frame, rot: 0, flipH: false, flipV: false },
              }),
              extension: reader.extension,
              dataVersion: reader.dataVersion,
              data: copyData(result, source),
              references: { assets: {}, elements: {} },
            };
          } finally {
            // 辞退した場合も標準処理が同じ解析結果を読んだ後で解放する。
            for (const part of opened) source.pkg.releaseXml(part);
          }
        });
      }
    }
  }
  read(data: XmlNode, source: FrameSource): SlideElement | undefined {
    return this.#byUri.get(data.attributes.uri ?? "")?.(data, source);
  }
}
