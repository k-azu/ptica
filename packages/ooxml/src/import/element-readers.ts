import type { CustomElement, Fill, JsonValue, Line, ShapeElement, TextBody } from "@ptica/core/app-api";
import { PptxImportError } from "./diagnostics.ts";
import { copyXml, type PptxGraphicFrameReadContext } from "./graphic-frames.ts";
import { expandedName, NS, type XmlNode } from "./xml.ts";

type NativeElement = "shape" | "connector" | "image" | "group" | "graphicFrame";
type ElementRepresentation =
  | { native: NativeElement }
  | { extension: string; dataVersion: number; data: JsonValue; references?: CustomElement["references"] };
export interface PptxElementReadContext extends PptxGraphicFrameReadContext {
  readonly id: string;
  readonly name: string;
  readonly fill: Fill;
  readonly line: Line;
  geometry(): Pick<ShapeElement, "geometry" | "adjustments" | "customGeometry">;
  text(): TextBody | undefined;
  image(relationshipId: string): string | undefined;
}
export interface PptxElementReader {
  namespace: string;
  name: string;
  /** 解決済みの書式は独立した値。辞退すると同じ名前の標準処理に進む。 */
  read(node: XmlNode, context: PptxElementReadContext): ElementRepresentation | undefined;
}

const standard: Record<string, NativeElement> = {
  sp: "shape",
  cxnSp: "connector",
  pic: "image",
  grpSp: "group",
  graphicFrame: "graphicFrame",
};

export class ElementReaders {
  private readonly readers = new Map<string, PptxElementReader["read"]>();
  constructor(readers: readonly PptxElementReader[]) {
    for (const [name, native] of Object.entries(standard)) this.readers.set(expandedName(NS.presentation, name), () => ({ native }));
    const seen = new Set<string>();
    for (const reader of readers) {
      const key = expandedName(reader.namespace, reader.name);
      if (seen.has(key)) throw new PptxImportError("invalid-options", `Duplicate element reader: ${key}`);
      seen.add(key);
      const fallback = this.readers.get(key);
      this.readers.set(key, (node, context) => reader.read(copyXml(node), context) ?? fallback?.(node, context));
    }
  }
  get(node: XmlNode) {
    return this.readers.get(expandedName(node.namespace, node.name));
  }
}
