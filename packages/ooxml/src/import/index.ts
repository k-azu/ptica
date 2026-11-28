import { strToU8 } from "fflate";
import { CONTENT_TYPE, REL } from "../package.ts";
import { PptxArchive } from "./archive.ts";
import { resolveChartStyle } from "./chart-style.ts";
import { ImportDiagnostics, PptxImportError } from "./diagnostics.ts";
import type { ImportLimits } from "./limits.ts";
import { partKey, partName, relationshipsPart } from "./paths.ts";
import { type PackageRelationship, readRelationships } from "./relationships.ts";
import { children, elements, expandedName, NS, readXml, requiredAttribute, type XmlContext, type XmlNode } from "./xml.ts";

const relation = (name: string) => `${NS.relationships}/${name}`;
const contentType = (name: string) => `application/vnd.openxmlformats-officedocument.${name}+xml`;
const kinds = {
  presentation: [NS.presentation, "presentation", CONTENT_TYPE.presentation],
  slide: [NS.presentation, "sld", CONTENT_TYPE.slide],
  slideLayout: [NS.presentation, "sldLayout", CONTENT_TYPE.slideLayout],
  slideMaster: [NS.presentation, "sldMaster", CONTENT_TYPE.slideMaster],
  theme: [NS.drawing, "theme", CONTENT_TYPE.theme],
  themeOverride: [NS.drawing, "themeOverride", contentType("themeOverride")],
  notesSlide: [NS.presentation, "notes", contentType("presentationml.notesSlide")],
  notesMaster: [NS.presentation, "notesMaster", contentType("presentationml.notesMaster")],
  tableStyles: [NS.drawing, "tblStyleLst", CONTENT_TYPE.tableStyles],
} as const;
type Kind = keyof typeof kinds;
const follow: Record<Kind, readonly Kind[]> = {
  presentation: ["theme", "tableStyles", "slideMaster"],
  slide: ["slideLayout", "notesSlide", "themeOverride"],
  slideLayout: ["slideMaster", "themeOverride"],
  slideMaster: ["theme", "slideLayout"],
  theme: [],
  themeOverride: [],
  tableStyles: [],
  notesSlide: ["notesMaster"],
  notesMaster: ["theme"],
};

export interface PackageSlide {
  id: string;
  part: string;
}

/** 変換器とパッケージ評価器で共有する内部API。 */
export class PptxPackage {
  readonly archive: PptxArchive;
  readonly diagnostics: ImportDiagnostics;
  readonly slides: PackageSlide[] = [];
  readonly metadataParts: string[] = [];
  readonly presentationPart: string;
  readonly slideSize: { cx: number; cy: number };
  readonly stats = { xmlParses: 0, relationshipParses: 0 };
  private readonly context: XmlContext;
  private readonly xmlCache = new Map<string, XmlNode>();
  private readonly relsCache = new Map<string, Map<string, PackageRelationship>>();
  private readonly defaults = new Map<string, string>();
  private readonly overrides = new Map<string, string>();

  private readonly visited = new Map<string, Kind>();

  constructor(bytes: Uint8Array, options: Partial<ImportLimits> = {}, lazySlides = false) {
    this.archive = new PptxArchive(bytes, options);
    this.diagnostics = new ImportDiagnostics(this.archive.limits.diagnostics);
    this.context = { limits: this.archive.limits, diagnostics: this.diagnostics, nodes: 0, resolveAlternateContent: resolveChartStyle };
    this.readContentTypes();
    if (!this.archive.has("_rels/.rels")) throw new PptxImportError("missing-part", "パッケージの関連ファイルがありません", "_rels/.rels");
    const rootRels = [...this.relationships("").values()];
    const office = rootRels.filter((rel) => rel.type === REL.officeDocument);
    if (office.length !== 1 || office[0]!.external)
      throw new PptxImportError("invalid-presentation", "プレゼンテーションの内部参照が1つ必要です");
    this.presentationPart = this.requirePart(office[0]!.target);
    const presentation = this.typedXml(this.presentationPart, "presentation");
    const sizes = children(presentation, NS.presentation, "sldSz");
    if (sizes.length !== 1) throw new PptxImportError("invalid-presentation", "スライドサイズが1つ必要です", this.presentationPart);
    const dimension = (key: string) => {
      const text = requiredAttribute(sizes[0]!, key, this.presentationPart);
      const value = Number(text);
      if (!/^\d+$/.test(text) || !Number.isSafeInteger(value) || value <= 0)
        throw new PptxImportError("invalid-presentation", "スライドサイズが不正です", this.presentationPart);
      return value;
    };
    this.slideSize = { cx: dimension("cx"), cy: dimension("cy") };
    const lists = children(presentation, NS.presentation, "sldIdLst");
    if (lists.length > 1) throw new PptxImportError("invalid-presentation", "スライド一覧が重複しています", this.presentationPart);
    const rels = this.relationships(this.presentationPart);
    const ids = new Set<number>();
    for (const node of lists.flatMap((list) => children(list, NS.presentation, "sldId"))) {
      const id = requiredAttribute(node, "id", this.presentationPart);
      if (!/^\d+$/.test(id) || !Number.isSafeInteger(Number(id)) || Number(id) > 0xffffffff || ids.has(Number(id)))
        throw new PptxImportError("invalid-presentation", "スライドIDが不正または重複しています", this.presentationPart);
      ids.add(Number(id));
      const rid = requiredAttribute(node, expandedName(NS.relationships, "id"), this.presentationPart);
      const rel = rels.get(rid);
      if (!rel || rel.type !== REL.slide || rel.external)
        throw new PptxImportError("invalid-presentation", `スライドの内部参照がありません: ${rid}`, this.presentationPart);
      this.slides.push({ id, part: this.requirePart(rel.target) });
    }
    // マスターの全レイアウトを読む（使っていないレイアウトもcupptxのレイアウトとして取り込むため。2026-11-02から）。
    // スライドは lazySlides なら変換するときに1枚ずつ読む。
    const queue: { part: string; kind: Kind }[] = [
      { part: this.presentationPart, kind: "presentation" },
      ...(lazySlides ? [] : this.slides.map((slide) => ({ part: slide.part, kind: "slide" as const }))),
    ];
    this.readParts(queue);
  }

  /** Strict形式の部品を読み、Transitionalへ読み替えたか。 */
  get strict(): boolean {
    return !!this.context.strict;
  }

  readSlide(part: string): XmlNode {
    this.readParts([{ part, kind: "slide" }]);
    return this.xml(part);
  }

  private readParts(queue: { part: string; kind: Kind }[]): void {
    const visited = this.visited;
    for (let i = 0; i < queue.length; i++) {
      const { part, kind } = queue[i]!;
      const key = partKey(part);
      const previous = visited.get(key);
      if (previous) {
        if (previous !== kind) throw new PptxImportError("invalid-relationship", "同じ部品が異なる役割で参照されています", part);
        continue;
      }
      visited.set(key, kind);
      this.typedXml(part, kind);
      this.metadataParts.push(part);
      for (const rel of this.relationships(part).values()) {
        const nextKind = follow[kind].find((candidate) => rel.type === relation(candidate));
        if (!nextKind) continue;
        if (rel.external) throw new PptxImportError("invalid-relationship", "マスター・レイアウトなどの構造部品は内部参照が必要です", part);
        queue.push({ part: this.requirePart(rel.target), kind: nextKind });
      }
    }
  }

  xml(part: string): XmlNode {
    const name = this.requirePart(part),
      key = partKey(name);
    const found = this.xmlCache.get(key);
    if (found) return found;
    const root = readXml(this.archive.read(name, this.archive.limits.xmlPartBytes), name, this.context);
    this.stats.xmlParses++;
    this.xmlCache.set(key, root);
    return root;
  }

  /** パッケージの外で組み立てたXML（組み込みの定義など）を、同じ制限と診断で読む。part は診断に示す部品名。 */
  parseXml(text: string, part: string): XmlNode {
    return readXml(strToU8(text), part, this.context);
  }

  releaseXml(part: string): void {
    this.xmlCache.delete(partKey(part));
  }

  relationships(part: string): ReadonlyMap<string, PackageRelationship> {
    const key = partKey(part);
    const cached = this.relsCache.get(key);
    if (cached) return cached;
    const relPart = part ? relationshipsPart(part) : "_rels/.rels";
    let result = new Map<string, PackageRelationship>();
    if (this.archive.has(relPart)) {
      if (this.contentType(relPart) !== "application/vnd.openxmlformats-package.relationships+xml")
        throw new PptxImportError("invalid-content-type", "関連ファイルのContentTypeが不正です", relPart);
      result = readRelationships(this.xml(relPart), part);
      this.stats.relationshipParses++;
      for (const rel of result.values()) {
        if (!rel.external && !this.archive.has(rel.target))
          this.diagnostics.add(
            rel.type === REL.image ? "missing-media" : "missing-related-part",
            "参照先の部品がありません",
            relPart,
            "missing",
          );
      }
    }
    this.relsCache.set(key, result);
    return result;
  }

  contentType(part: string): string | undefined {
    return this.overrides.get(partKey(part)) ?? this.defaults.get(partKey(part.slice(part.lastIndexOf(".") + 1)));
  }

  private requirePart(part: string): string {
    const found = this.archive.canonicalName(part);
    if (found === undefined) throw new PptxImportError("missing-part", `必要な部品がありません: ${part}`, part);
    return found;
  }

  private typedXml(part: string, kind: Kind): XmlNode {
    const [namespace, name, type] = kinds[kind];
    if (this.contentType(part) !== type) throw new PptxImportError("unsupported-content-type", `部品の形式が${kind}と一致しません`, part);
    const root = this.xml(part);
    if (root.namespace !== namespace || root.name !== name)
      throw new PptxImportError("invalid-part", `部品のルート要素が${kind}と一致しません`, part);
    return root;
  }

  private readContentTypes(): void {
    const part = "[Content_Types].xml";
    const root = this.xml(part);
    if (root.namespace !== NS.contentTypes || root.name !== "Types")
      throw new PptxImportError("invalid-content-types", "ContentTypesのルート要素が不正です", part);
    for (const node of elements(root)) {
      const type = requiredAttribute(node, "ContentType", part);
      if (node.namespace !== NS.contentTypes) throw new PptxImportError("invalid-content-types", "ContentTypesの名前空間が不正です", part);
      if (node.name === "Default") {
        const extension = requiredAttribute(node, "Extension", part);
        if (/[./\\:%?#\s]/.test(extension)) throw new PptxImportError("invalid-content-types", "既定の拡張子が不正です", part);
        const key = partKey(extension);
        if (this.defaults.has(key)) throw new PptxImportError("invalid-content-types", "既定のContentTypeが重複しています", part);
        this.defaults.set(key, type);
      } else if (node.name === "Override") {
        const raw = requiredAttribute(node, "PartName", part);
        if (!raw.startsWith("/"))
          throw new PptxImportError("invalid-content-types", "PartNameはパッケージのルートから指定してください", part);
        const key = partKey(partName(raw.slice(1)));
        if (this.overrides.has(key)) throw new PptxImportError("invalid-content-types", "部品のContentTypeが重複しています", part);
        this.overrides.set(key, type);
      } else throw new PptxImportError("invalid-content-types", "ContentTypesの子要素が不正です", part);
    }
  }
}

export function openPptxPackage(bytes: Uint8Array, options?: Partial<ImportLimits>): PptxPackage {
  return new PptxPackage(bytes, options);
}
