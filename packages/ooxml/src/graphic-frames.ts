import type { CustomElement, Diagnostic, GroupElement } from "@ptica/core/app-api";

import { writingElement } from "./errors.ts";
import type { PackageBuilder, PartData, Relationship } from "./package.ts";
import { xmlError } from "./xml.ts";

/** パーツの名前と関係IDは出力側が割り当てる。子の関係を使うXMLは割り当て後に組み立てる。 */
export interface PptxGraphicPart {
  /** ppt直下のディレクトリ名と、ドットを除いた拡張子。ファイル名はホストが決める。 */
  directory: string;
  /** パーツ名の語幹。指定がない場合もホストが一意な名前を割り当てる。 */
  nameHint?: string;
  extension: string;
  contentType: string;
  data: PartData | ((context: Pick<PptxGraphicFrameContext, "relate">) => string);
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

/** グループ拡張を直接出力する。未登録の版は通常の子図形へ展開する。 */
export interface PptxGroupFrameWriter {
  extension: string;
  dataVersion: number;
  write(group: Readonly<GroupElement>, context: PptxGraphicFrameContext): PptxGraphicData;
}

/**
 * Return XML that a writer returned, or throw when it is not well-formed, so that the package never holds a part that
 * PowerPoint has to repair. A fragment is markup inside a part. Call it inside writingElement to name the element.
 */
export function writtenXml(xml: string, fragment: boolean): string {
  const error = xmlError(xml, fragment);
  if (error) throw new Error(`The writer returned XML that is not well-formed: ${error}`);
  return xml;
}

/** Parts that the SDK's own serializers build, such as chart parts, whose XML export trusts without parsing it again. */
const sdkParts = new WeakSet<PptxGraphicPart>();
export function sdkPart(part: PptxGraphicPart): PptxGraphicPart {
  sdkParts.add(part);
  return part;
}

/** スライド・原本・拡張パーツはいずれもppt直下の各ディレクトリにある。 */
function addGraphicPart(pkg: PackageBuilder, part: PptxGraphicPart, allocateName: (part: PptxGraphicPart) => string): string {
  const file = allocateName(part);
  const rels: Relationship[] = [];
  const data =
    typeof part.data === "function"
      ? part.data({
          relate(type, child) {
            const target = addGraphicPart(pkg, child, allocateName);
            const id = `rId${rels.length + 1}`;
            rels.push({ id, type, target });
            return id;
          },
        })
      : part.data;
  pkg.addPart(`ppt/${file}`, part.contentType, typeof data === "string" && !sdkParts.has(part) ? writtenXml(data, false) : data, rels);
  return `../${file}`;
}

export class GraphicFrameWriters {
  readonly #writers = new Map<string, PptxGraphicFrameWriter>();
  readonly #pkg: PackageBuilder;
  readonly #lang: string;
  #partNumbers = new Map<string, number>();

  constructor(pkg: PackageBuilder, writers: readonly PptxGraphicFrameWriter[], lang: string) {
    this.#pkg = pkg;
    this.#lang = lang;
    for (const writer of writers) {
      if (this.#writers.has(writer.extension)) throw new Error(`Duplicate PPTX element writer: ${writer.extension}`);
      this.#writers.set(writer.extension, writer);
    }
  }

  has(element: CustomElement): boolean {
    return this.#writers.get(element.extension)?.dataVersion === element.dataVersion;
  }

  write(element: CustomElement, addRel: (type: string, target: string) => string, diagnostics: Diagnostic[]): PptxGraphicData {
    const writer = this.#writers.get(element.extension);
    if (!writer || writer.dataVersion !== element.dataVersion) throw new Error(`No PPTX converter for the custom element: ${element.id}`);
    return writingElement(element, () => {
      const data = writer.write(element, this.context(element, addRel, diagnostics));
      writtenXml(data.xml, true);
      return data;
    });
  }
  allocatePartName(part: Pick<PptxGraphicPart, "directory" | "nameHint" | "extension">): string {
    if (!/^[A-Za-z][A-Za-z0-9_-]*$/.test(part.directory) || !/^[A-Za-z0-9]+$/.test(part.extension))
      throw new Error("The extension part directory or file extension is invalid.");
    const stem = part.nameHint ?? "pticaExt";
    if (!/^[A-Za-z][A-Za-z_-]*$/.test(stem)) throw new Error("The extension part name stem is invalid.");
    const key = `${part.directory}/${stem}`;
    const number = (this.#partNumbers.get(key) ?? 0) + 1;
    this.#partNumbers.set(key, number);
    return `${part.directory}/${stem}${number}.${part.extension}`;
  }

  context(element: { id: string }, addRel: (type: string, target: string) => string, diagnostics: Diagnostic[]): PptxGraphicFrameContext {
    return {
      relate: (type, part) =>
        addRel(
          type,
          addGraphicPart(this.#pkg, part, (p) => this.allocatePartName(p)),
        ),
      warn: (code, message) => diagnostics.push({ severity: "warning", code, message, path: ["elements", element.id] }),
      lang: this.#lang,
    };
  }
}
