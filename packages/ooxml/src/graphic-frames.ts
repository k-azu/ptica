import { type CustomElement, type GroupElement, OperationError, type ShapeElement } from "@ptica/core/app-api";

import { writingElement } from "./errors.ts";
import { xmlText } from "./import/encoding.ts";
import type { PackageBuilder, PartData } from "./package.ts";
import { SlideContext, shapeXml, textBodyXml } from "./slide.ts";
import { xmlError } from "./xml.ts";

/** パーツの名前と関係IDは出力側が割り当てる。子の関係を使うXMLは割り当て後に組み立てる。 */
export interface PptxGraphicPart {
  /** ppt直下のディレクトリ名と、ドットを除いた拡張子。ファイル名はホストが決める。 */
  directory: string;
  /** パーツ名の語幹。指定がない場合もホストが一意な名前を割り当てる。 */
  nameHint?: string;
  extension: string;
  contentType: string;
  data: PartData | ((part: PptxPartContext) => string);
}
/** The part whose XML a writer builds. The relationships of its XML, such as those of images and links, belong to it. */
export interface PptxPartContext {
  /** Adds an internal part that this part refers to, and returns the relationship ID to write in its XML. */
  relate(type: string, part: PptxGraphicPart): string;
  /** The DrawingML of a shape, as slides write it. */
  shape(element: ShapeElement): string;
  /** The text body of a shape, as slides write it, or an empty string for a shape without text. */
  text(element: ShapeElement): string;
}
export interface PptxGraphicFrameContext {
  /** この要素またはパーツから参照する内部パーツを追加し、XMLに書く関係IDを返す。 */
  relate(type: string, part: PptxGraphicPart): string;
  /** 出力時に失われる情報や描画との差を、この要素の診断に追加する。 */
  warn(code: string, message: string): void;
  /** The language, as a BCP 47 tag, of text that the writer generates without a style of its own, such as chart text: the most common language of the document's text, or ja-JP without text. */
  readonly lang: string;
}
export interface PptxGraphicData {
  uri: string;
  /** a:graphicDataの子要素。拡張が使う名前空間はその要素に宣言する。 */
  xml: string;
}
export interface PptxGraphicFrameWriter {
  extension: string;
  dataVersion: number;
  write(element: Readonly<CustomElement>, context: PptxGraphicFrameContext): PptxGraphicData;
}
/** Writes a group that an extension binds, such as a SmartArt diagram, as one graphic frame with parts of its own. */
export interface PptxDiagramGroupWriter {
  extension: string;
  dataVersion: number;
  write(group: GroupElement, context: PptxGraphicFrameContext): PptxGraphicData;
}

/**
 * Return XML that a writer returned, or throw when it is not well-formed, so that the package never holds a part that
 * PowerPoint has to repair. A fragment is markup inside a part. Call it inside writingElement to name the element.
 */
export function writtenXml(xml: string, fragment: boolean): string {
  const error = xmlError(xml, fragment);
  if (error) throw new OperationError("invalid-custom-export", `The writer returned XML that is not well-formed: ${error}`);
  return xml;
}

/** Throw when a part that a writer returned is XML that is not well-formed: text, or bytes whose content type is XML. */
function checkPart(data: PartData, contentType: string): void {
  if (typeof data === "string") writtenXml(data, false);
  else if (/[/+]xml$/i.test(contentType)) writtenXml(decodedXml(data), false);
}

/** The text of an XML part that a writer returned as bytes, decoded as the import reads parts. */
function decodedXml(bytes: Uint8Array): string {
  try {
    return xmlText(bytes, "");
  } catch (error) {
    const reason = error instanceof Error ? error.message : String(error);
    throw new OperationError("invalid-custom-export", `The writer returned an XML part that cannot be decoded: ${reason}`, {
      cause: error,
    });
  }
}

/** The directories under ppt whose parts the export names itself. A part of a writer there could take one of the names. */
const EXPORT_DIRECTORIES = new Set(["media", "notesmasters", "notesslides", "slidelayouts", "slidemasters", "slides", "theme"]);

/** Parts that the SDK's own serializers build, such as chart parts, whose XML export trusts without parsing it again. */
const sdkParts = new WeakSet<PptxGraphicPart>();
export function sdkPart(part: PptxGraphicPart): PptxGraphicPart {
  sdkParts.add(part);
  return part;
}

/** The writers of the graphic frames of custom elements and of the groups that an extension binds, for one export. */
export class GraphicFrameWriters {
  readonly #writers = new Map<string, PptxGraphicFrameWriter>();
  readonly #group: PptxDiagramGroupWriter | undefined;
  readonly #pkg: PackageBuilder;
  readonly #lang: string;
  #partNumbers = new Map<string, number>();
  #drawings = 0;

  constructor(pkg: PackageBuilder, writers: readonly PptxGraphicFrameWriter[], group: PptxDiagramGroupWriter | undefined, lang: string) {
    this.#pkg = pkg;
    this.#lang = lang;
    this.#group = group;
    for (const writer of writers) {
      if (this.#writers.has(writer.extension))
        throw new OperationError("duplicate-id", `Duplicate PPTX element writer: ${writer.extension}`);
      this.#writers.set(writer.extension, writer);
    }
  }

  has(element: CustomElement): boolean {
    return this.#writers.get(element.extension)?.dataVersion === element.dataVersion;
  }

  /** The graphic frame of a custom element, in the part that ctx writes. */
  write(element: CustomElement, ctx: SlideContext): PptxGraphicData {
    const writer = this.#writers.get(element.extension);
    if (!writer || writer.dataVersion !== element.dataVersion)
      throw new OperationError("missing-writer", `No PPTX converter for the custom element: ${element.id}`);
    return writingElement(element, () => graphic(writer.write(element, this.#context(element, ctx))));
  }

  /** The graphic frame of a group that an extension binds, or undefined to write the group's children. */
  group(group: GroupElement, ctx: SlideContext): PptxGraphicData | undefined {
    const binding = group.binding!;
    const writer = this.#group;
    if (writer?.extension !== binding.extension || writer.dataVersion !== binding.dataVersion) return undefined;
    return writingElement(group, () => graphic(writer.write(group, this.#context(group, ctx))));
  }

  #context(element: { id: string }, ctx: SlideContext): PptxGraphicFrameContext {
    return {
      relate: (type, part) => ctx.addRel(type, this.#add(part, element, ctx)),
      warn: (code, message) => ctx.diagnostics.push({ severity: "warning", code, message, path: ["elements", element.id] }),
      lang: this.#lang,
    };
  }

  /**
   * Adds part, and the parts that its XML relates, to the package. Returns its target relative to the part that refers
   * to it, since every extension part is in a directory directly under ppt as slides, masters and layouts are.
   */
  #add(part: PptxGraphicPart, element: { id: string }, parent: SlideContext): string {
    const file = this.#allocatePartName(part);
    let data = part.data;
    let rels: SlideContext["rels"] = [];
    if (typeof data === "function") {
      const own = new SlideContext(parent.writers, {
        path: ["elements", element.id],
        guidScope: { scope: "drawing", index: this.#drawings++ },
        rels: [],
      });
      data = data({
        relate: (type, child) => own.addRel(type, this.#add(child, element, own)),
        shape: (el) => shapeXml(el, own, ["elements", el.id]),
        text: (el) => (el.text ? textBodyXml(el.text, own, ["elements", el.id, "text"]) : ""),
      });
      rels = own.rels;
    }
    if (!sdkParts.has(part)) checkPart(data, part.contentType);
    this.#pkg.addPart(`ppt/${file}`, part.contentType, data, rels);
    return `../${file}`;
  }

  #allocatePartName(part: Pick<PptxGraphicPart, "directory" | "nameHint" | "extension">): string {
    if (!/^[A-Za-z][A-Za-z0-9_-]*$/.test(part.directory) || !/^[A-Za-z0-9]+$/.test(part.extension))
      throw new OperationError("invalid-custom-export", "The extension part directory or file extension is invalid.");
    // Part names differ only in case for OPC, so the directory does too.
    if (EXPORT_DIRECTORIES.has(part.directory.toLowerCase()))
      throw new OperationError("invalid-custom-export", `The directory ppt/${part.directory} holds the export's own parts.`);
    const stem = part.nameHint ?? "pticaExt";
    if (!/^[A-Za-z][A-Za-z_-]*$/.test(stem)) throw new OperationError("invalid-custom-export", "The extension part name stem is invalid.");
    const key = `${part.directory}/${stem}`;
    const number = (this.#partNumbers.get(key) ?? 0) + 1;
    this.#partNumbers.set(key, number);
    return `${part.directory}/${stem}${number}.${part.extension}`;
  }
}

/** Returns the graphic data that a writer returned, or throws when its XML is not well-formed. */
function graphic(data: PptxGraphicData): PptxGraphicData {
  writtenXml(data.xml, true);
  return data;
}
