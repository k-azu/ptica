// OPCパッケージ（ZIP内のパーツとリレーションシップ）の組み立て。
import { type Zippable, zipSync } from "fflate";
import { partKey } from "./import/paths.ts";
import { attrs, XML_DECL } from "./xml.ts";

export function zipParts(files: Zippable): Uint8Array {
  // ZIP stores local calendar fields, so construct midnight in the current time zone.
  return zipSync(files, { level: 6, mtime: new Date(1980, 0, 1) });
}

export const REL = {
  officeDocument: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
  coreProperties: "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties",
  extendedProperties: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties",
  slideMaster: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster",
  slideLayout: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout",
  slide: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide",
  notesSlide: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide",
  notesMaster: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster",
  theme: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme",
  presProps: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps",
  viewProps: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/viewProps",
  tableStyles: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles",
  image: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
  hyperlink: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
} as const;

const CT_PREFIX = "application/vnd.openxmlformats-officedocument.";
export const CONTENT_TYPE = {
  presentation: `${CT_PREFIX}presentationml.presentation.main+xml`,
  slideMaster: `${CT_PREFIX}presentationml.slideMaster+xml`,
  slideLayout: `${CT_PREFIX}presentationml.slideLayout+xml`,
  slide: `${CT_PREFIX}presentationml.slide+xml`,
  notesSlide: `${CT_PREFIX}presentationml.notesSlide+xml`,
  notesMaster: `${CT_PREFIX}presentationml.notesMaster+xml`,
  theme: `${CT_PREFIX}theme+xml`,
  presProps: `${CT_PREFIX}presentationml.presProps+xml`,
  viewProps: `${CT_PREFIX}presentationml.viewProps+xml`,
  tableStyles: `${CT_PREFIX}presentationml.tableStyles+xml`,
  coreProperties: "application/vnd.openxmlformats-package.core-properties+xml",
  extendedProperties: `${CT_PREFIX}extended-properties+xml`,
} as const;

export interface Relationship {
  id: string;
  type: string;
  /** リレーションシップを持つパーツからの相対パス。外部リンクの場合はURL。 */
  target: string;
  external?: boolean;
}

export type PartData = string | Uint8Array;

interface Part {
  contentType: string | null;
  data: PartData;
  rels: Relationship[];
}

/** 拡張子で種類を宣言するバイナリのパーツ。 */
const DEFAULT_CONTENT_TYPES: Record<string, string> = {
  png: "image/png",
  jpeg: "image/jpeg",
  gif: "image/gif",
  svg: "image/svg+xml",
  xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
};

/** パーツを登録し、[Content_Types].xml と .rels を生成してファイル一覧にする。 */
export class PackageBuilder {
  private readonly parts = new Map<string, Part>();
  private readonly partKeys = new Set<string>();
  private readonly rootRels: Relationship[] = [];

  addPart(path: string, contentType: string, data: PartData, rels: Relationship[] = []): void {
    const key = partKey(path);
    if (this.partKeys.has(key)) throw new Error(`Duplicate part: ${path}`);
    const ext = path.slice(path.lastIndexOf(".") + 1);
    const coveredByDefault = data instanceof Uint8Array && DEFAULT_CONTENT_TYPES[ext] === contentType;
    this.partKeys.add(key);
    this.parts.set(path, { contentType: coveredByDefault ? null : contentType, data, rels });
  }

  /** Add a binary part (such as an image) whose content type is inferred from its file extension. */
  addBinaryPart(path: string, data: Uint8Array): void {
    const key = partKey(path);
    if (this.partKeys.has(key)) throw new Error(`Duplicate part: ${path}`);
    const ext = path.slice(path.lastIndexOf(".") + 1);
    if (!DEFAULT_CONTENT_TYPES[ext]) throw new Error(`Unsupported file extension: ${path}`);
    this.partKeys.add(key);
    this.parts.set(path, { contentType: null, data, rels: [] });
  }

  addRootRel(rel: Relationship): void {
    this.rootRels.push(rel);
  }

  files(): Map<string, PartData> {
    const out = new Map<string, PartData>();
    out.set("[Content_Types].xml", this.contentTypes());
    out.set("_rels/.rels", relsXml(this.rootRels));
    for (const [path, part] of this.parts) {
      out.set(path, part.data);
      if (part.rels.length > 0) out.set(relsPathOf(path), relsXml(part.rels));
    }
    return out;
  }

  private contentTypes(): string {
    let xml = `${XML_DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`;
    xml += `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>`;
    xml += `<Default Extension="xml" ContentType="application/xml"/>`;
    const usedExts = new Set([...this.parts.keys()].map((p) => p.slice(p.lastIndexOf(".") + 1)));
    for (const [ext, type] of Object.entries(DEFAULT_CONTENT_TYPES)) {
      if (usedExts.has(ext)) xml += `<Default${attrs({ Extension: ext, ContentType: type })}/>`;
    }
    for (const [path, part] of this.parts) {
      if (part.contentType) xml += `<Override${attrs({ PartName: `/${path}`, ContentType: part.contentType })}/>`;
    }
    return `${xml}</Types>`;
  }
}

function relsPathOf(path: string): string {
  const i = path.lastIndexOf("/");
  return i < 0 ? `_rels/${path}.rels` : `${path.slice(0, i)}/_rels/${path.slice(i + 1)}.rels`;
}

function relsXml(rels: Relationship[]): string {
  let xml = `${XML_DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`;
  for (const r of rels) {
    xml += `<Relationship${attrs({ Id: r.id, Type: r.type, Target: r.target, TargetMode: r.external ? "External" : undefined })}/>`;
  }
  return `${xml}</Relationships>`;
}
