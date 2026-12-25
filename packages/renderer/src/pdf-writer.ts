// PDFの組み立て。DOMを使わず、ページの画像と透明な文字・リンクからバイト列を作る。
// 構造は Adobe PDF 1.4 Reference に従う。文字は描画モード3（見えない）で画像に重ね、検索と選択だけに使う。
import { OperationError, type TextLink } from "@ptica/core/app-api";

export interface PdfTextRun {
  text: string;
  /** 1文字の送りが (a, b)、文字の高さが (c, d)、左下が (e, f)。単位はpt、原点はページの左下。 */
  matrix: readonly [number, number, number, number, number, number];
}
export interface PdfLink {
  /** A URL, or a slide of the document. Without a page for the slide, the page has no link there. */
  target: TextLink;
  /** 左下と右上（pt）。 */
  rect: readonly [number, number, number, number];
}
export interface PdfPage {
  slideId?: string;
  image: { width: number; height: number; data: Uint8Array };
  text: PdfTextRun[];
  links: PdfLink[];
}

const number = (value: number) => String(Math.round(value * 1000) / 1000);
const hex = (value: number, digits: number) => value.toString(16).toUpperCase().padStart(digits, "0");

/** 空の字形だけのTrueType。見えない文字に実在の書体は要らないが、埋め込まないと閲覧ソフトが代替書体を探す。 */
export function glyphlessFont(): Uint8Array {
  const table = (size: number, write: (view: DataView) => void) => {
    const bytes = new Uint8Array(size);
    write(new DataView(bytes.buffer));
    return bytes;
  };
  const head = table(54, (v) => {
    v.setUint32(0, 0x00010000);
    v.setUint32(4, 0x00010000);
    v.setUint32(12, 0x5f0f3cf5);
    v.setUint16(16, 0x000b);
    v.setUint16(18, 1000);
    v.setInt16(40, 1000);
    v.setInt16(42, 1000);
    v.setUint16(48, 8);
    v.setInt16(50, 0);
  });
  const hhea = table(36, (v) => {
    v.setUint32(0, 0x00010000);
    v.setInt16(4, 1000);
    v.setUint16(10, 1000);
    v.setInt16(16, 1);
    v.setUint16(34, 2);
  });
  const maxp = table(32, (v) => {
    v.setUint32(0, 0x00010000);
    v.setUint16(4, 2);
    v.setUint16(14, 1);
  });
  const hmtx = table(8, (v) => {
    v.setUint16(0, 1000);
    v.setUint16(4, 1000);
  });
  const tables: [string, Uint8Array][] = [
    ["glyf", new Uint8Array(4)],
    ["head", head],
    ["hhea", hhea],
    ["hmtx", hmtx],
    ["loca", new Uint8Array(6)],
    ["maxp", maxp],
  ];
  const checksum = (bytes: Uint8Array) => {
    let sum = 0;
    for (let i = 0; i < bytes.length; i += 4)
      sum = (sum + (((bytes[i] ?? 0) << 24) | ((bytes[i + 1] ?? 0) << 16) | ((bytes[i + 2] ?? 0) << 8) | (bytes[i + 3] ?? 0))) >>> 0;
    return sum;
  };
  let offset = 12 + tables.length * 16;
  const size = tables.reduce((n, [, bytes]) => n + Math.ceil(bytes.length / 4) * 4, offset);
  const font = new Uint8Array(size);
  const view = new DataView(font.buffer);
  view.setUint32(0, 0x00010000);
  view.setUint16(4, tables.length);
  view.setUint16(6, 64);
  view.setUint16(8, 2);
  view.setUint16(10, tables.length * 16 - 64);
  for (const [i, [tag, bytes]] of tables.entries()) {
    const entry = 12 + i * 16;
    for (let c = 0; c < 4; c++) font[entry + c] = tag.charCodeAt(c);
    view.setUint32(entry + 4, checksum(bytes));
    view.setUint32(entry + 8, offset);
    view.setUint32(entry + 12, bytes.length);
    font.set(bytes, offset);
    offset += Math.ceil(bytes.length / 4) * 4;
  }
  const headOffset = view.getUint32(12 + 16 + 8);
  view.setUint32(headOffset + 8, (0xb1b0afba - checksum(font)) >>> 0);
  return font;
}

/** 文字から重複のないCIDを振る。CIDは1から数え、コードポイントごとに1つ（BMP外の文字も1文字として扱う）。 */
class CidTable {
  readonly #ids = new Map<string, number>();
  encode(text: string): string {
    let out = "";
    for (const char of text) {
      let id = this.#ids.get(char);
      if (id === undefined) {
        id = this.#ids.size + 1;
        if (id > 0xffff) throw new OperationError("limit-exceeded", "The PDF uses more distinct characters than supported.");
        this.#ids.set(char, id);
      }
      out += hex(id, 4);
    }
    return out;
  }
  get size(): number {
    return this.#ids.size;
  }
  /** CIDからUnicodeへの対応。これがあるので、閲覧ソフトが検索とコピーで元の文字を返せる。 */
  toUnicode(): string {
    const entries = [...this.#ids].map(([char, id]) => {
      let target = "";
      for (let i = 0; i < char.length; i++) target += hex(char.charCodeAt(i), 4);
      return `<${hex(id, 4)}> <${target}>`;
    });
    const blocks: string[] = [];
    for (let i = 0; i < entries.length; i += 100) {
      const part = entries.slice(i, i + 100);
      blocks.push(`${part.length} beginbfchar\n${part.join("\n")}\nendbfchar`);
    }
    return [
      "/CIDInit /ProcSet findresource begin",
      "12 dict begin",
      "begincmap",
      "/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def",
      "/CMapName /Adobe-Identity-UCS def",
      "/CMapType 2 def",
      "1 begincodespacerange",
      "<0000> <FFFF>",
      "endcodespacerange",
      ...blocks,
      "endcmap",
      "CMapName currentdict /CMap defineresource pop",
      "end",
      "end",
    ].join("\n");
  }
  /** すべてのCIDを空の字形（GID 1）へ向ける。 */
  glyphMap(): Uint8Array {
    const map = new Uint8Array((this.size + 1) * 2);
    for (let i = 3; i < map.length; i += 2) map[i] = 1;
    return map;
  }
}

/** URIはASCIIだけを書ける。閲覧ソフトで開ける種類に限り、それ以外はリンクにしない。 */
export function pdfLinkUri(url: string): string | undefined {
  try {
    const parsed = new URL(url);
    return ["http:", "https:", "mailto:"].includes(parsed.protocol) ? parsed.href : undefined;
  } catch {
    return undefined;
  }
}

export function writePdf(size: { width: number; height: number }, pages: PdfPage[]): Uint8Array {
  const encoder = new TextEncoder();
  const chunks: Uint8Array[] = [];
  const offsets: number[] = [0];
  let length = 0;
  const put = (value: string | Uint8Array) => {
    const data = typeof value === "string" ? encoder.encode(value) : value;
    chunks.push(data);
    length += data.length;
  };
  const object = (id: number, value: string, stream?: Uint8Array) => {
    offsets[id] = length;
    put(`${id} 0 obj\n${value}\n`);
    if (stream) {
      put("stream\n");
      put(stream);
      put("\nendstream\n");
    }
    put("endobj\n");
  };
  const CATALOG = 1,
    PAGES = 2,
    FONT = 3,
    CID_FONT = 4,
    DESCRIPTOR = 5,
    FONT_FILE = 6,
    TO_UNICODE = 7,
    GLYPH_MAP = 8;
  let next = 9;
  const cids = new CidTable();
  put("%PDF-1.4\n%ptica\n");
  object(CATALOG, `<< /Type /Catalog /Pages ${PAGES} 0 R >>`);
  // A link can lead to a later page.
  const kids = pages.map(() => next++);
  const linkTarget = (target: TextLink): string | undefined => {
    if ("slideId" in target) {
      const index = pages.findIndex(({ slideId }) => slideId === target.slideId);
      return index < 0 ? undefined : `/Dest [${kids[index]} 0 R /Fit]`;
    }
    const uri = pdfLinkUri(target.url);
    return uri && `/A << /Type /Action /S /URI /URI <${[...encoder.encode(uri)].map((b) => hex(b, 2)).join("")}> >>`;
  };
  for (const [index, page] of pages.entries()) {
    const pageId = kids[index]!,
      imageId = next++,
      contentId = next++;
    const links = page.links.flatMap(({ target, rect }) => {
      const action = linkTarget(target);
      return action ? [{ id: next++, action, rect }] : [];
    });
    const annotations = links.length ? ` /Annots [${links.map((link) => `${link.id} 0 R`).join(" ")}]` : "";
    const fonts = page.text.length ? ` /Font << /F0 ${FONT} 0 R >>` : "";
    object(
      pageId,
      `<< /Type /Page /Parent ${PAGES} 0 R /MediaBox [0 0 ${size.width} ${size.height}] /Resources << /XObject << /Im0 ${imageId} 0 R >>${fonts} >> /Contents ${contentId} 0 R${annotations} >>`,
    );
    object(
      imageId,
      `<< /Type /XObject /Subtype /Image /Width ${page.image.width} /Height ${page.image.height} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /FlateDecode /Length ${page.image.data.length} >>`,
      page.image.data,
    );
    const runs = page.text.map((run) => `${run.matrix.map(number).join(" ")} Tm <${cids.encode(run.text)}> Tj`);
    const text = runs.length ? `\nBT 3 Tr /F0 1 Tf\n${runs.join("\n")}\nET` : "";
    const content = encoder.encode(`q ${size.width} 0 0 ${size.height} 0 0 cm /Im0 Do Q${text}`);
    object(contentId, `<< /Length ${content.length} >>`, content);
    for (const link of links)
      object(link.id, `<< /Type /Annot /Subtype /Link /Rect [${link.rect.map(number).join(" ")}] /Border [0 0 0] ${link.action} >>`);
  }
  object(PAGES, `<< /Type /Pages /Count ${pages.length} /Kids [${kids.map((id) => `${id} 0 R`).join(" ")}] >>`);
  if (cids.size) {
    const font = glyphlessFont();
    const map = cids.glyphMap();
    const unicode = encoder.encode(cids.toUnicode());
    object(
      FONT,
      `<< /Type /Font /Subtype /Type0 /BaseFont /PticaGlyphless /Encoding /Identity-H /DescendantFonts [${CID_FONT} 0 R] /ToUnicode ${TO_UNICODE} 0 R >>`,
    );
    object(
      CID_FONT,
      `<< /Type /Font /Subtype /CIDFontType2 /BaseFont /PticaGlyphless /CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> /FontDescriptor ${DESCRIPTOR} 0 R /DW 1000 /CIDToGIDMap ${GLYPH_MAP} 0 R >>`,
    );
    object(
      DESCRIPTOR,
      `<< /Type /FontDescriptor /FontName /PticaGlyphless /Flags 5 /FontBBox [0 0 1000 1000] /ItalicAngle 0 /Ascent 1000 /Descent 0 /CapHeight 1000 /StemV 80 /FontFile2 ${FONT_FILE} 0 R >>`,
    );
    object(FONT_FILE, `<< /Length ${font.length} /Length1 ${font.length} >>`, font);
    object(TO_UNICODE, `<< /Length ${unicode.length} >>`, unicode);
    object(GLYPH_MAP, `<< /Length ${map.length} >>`, map);
  } else for (const id of [FONT, CID_FONT, DESCRIPTOR, FONT_FILE, TO_UNICODE, GLYPH_MAP]) object(id, "null");
  const xref = length;
  put(`xref\n0 ${offsets.length}\n0000000000 65535 f \n`);
  for (const offset of offsets.slice(1)) put(`${String(offset).padStart(10, "0")} 00000 n \n`);
  put(`trailer\n<< /Size ${offsets.length} /Root ${CATALOG} 0 R >>\nstartxref\n${xref}\n%%EOF\n`);
  const result = new Uint8Array(length);
  let cursor = 0;
  for (const chunk of chunks) {
    result.set(chunk, cursor);
    cursor += chunk.length;
  }
  return result;
}
