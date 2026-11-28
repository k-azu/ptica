import { Inflate, strFromU8, strToU8 } from "fflate";

// 文書パッケージはooxmlに依存させず、展開前後のサイズとCRCを検査する。
class ArchiveError extends Error {
  constructor(_code: string, message: string, part?: string) {
    super(part ? `${message}: ${part}` : message);
  }
}
function partName(name: string): string {
  if (
    !name ||
    name.includes("\\") ||
    name.split("/").some((p) => !p || p === "." || p === "..") ||
    [...name].some((c) => c.charCodeAt(0) < 32)
  )
    throw new Error("文書ZIPのファイル名が不正です");
  return name;
}
const partKey = (name: string) => name;
function utf8(bytes: Uint8Array, _context: string): string {
  const name = strFromU8(bytes);
  const encoded = strToU8(name);
  if (encoded.length !== bytes.length || encoded.some((b, i) => b !== bytes[i]))
    throw new Error("文書ZIPのファイル名がUTF-8ではありません");
  return name;
}

interface Entry {
  name: string;
  method: number;
  start: number;
  size: number;
  compressedSize: number;
  crc: number;
}

const crcTable = Uint32Array.from({ length: 256 }, (_, value) => {
  let crc = value;
  for (let i = 0; i < 8; i++) crc = (crc >>> 1) ^ (crc & 1 ? 0xedb88320 : 0);
  return crc >>> 0;
});

/** 中央ディレクトリを一度だけ索引化する。展開済み部品は再展開しない。 */
export class DocumentArchive {
  readonly limits: { compressedBytes: number; expandedBytes: number; files: number };
  readonly stats = { entries: 0, declaredBytes: 0, expandedBytes: 0, reads: 0, compressedBytesFed: 0 };
  private readonly entries = new Map<string, Entry>();
  private readonly cache = new Map<string, Uint8Array>();
  private failed: ArchiveError | undefined;
  private readonly bytes: Uint8Array;

  constructor(bytes: Uint8Array, maxBytes: number) {
    this.bytes = bytes;
    this.limits = { compressedBytes: maxBytes, expandedBytes: maxBytes, files: 10000 };
    if (bytes.length > this.limits.compressedBytes) throw new ArchiveError("limit-exceeded", "文書の圧縮サイズが上限を超えています");
    if (bytes[0] === 0xd0 && bytes[1] === 0xcf)
      throw new ArchiveError("unsupported-format", "暗号化されたOfficeファイル・旧PPT形式には対応していません");
    this.index();
  }

  names(): string[] {
    return [...this.entries.values()].map((entry) => entry.name);
  }
  has(name: string): boolean {
    return this.entries.has(partKey(name));
  }
  canonicalName(name: string): string | undefined {
    return this.entries.get(partKey(name))?.name;
  }

  read(name: string, maxBytes = this.limits.expandedBytes): Uint8Array {
    if (this.failed) throw this.failed;
    const key = partKey(name);
    const entry = this.entries.get(key);
    if (!entry) throw new ArchiveError("missing-part", `部品がありません: ${name}`, name);
    if (entry.size > maxBytes) throw new ArchiveError("limit-exceeded", "部品のサイズが上限を超えています", name);
    const cached = this.cache.get(key);
    if (cached) return cached;
    this.stats.reads++;
    let used = 0;
    let crc = 0xffffffff;
    const output = new Uint8Array(entry.size);
    const receive = (chunk: Uint8Array) => {
      // 宣言サイズを偽装したデータも、次の圧縮チャンクを与える前に止める。
      this.stats.expandedBytes += chunk.length;
      if (this.stats.expandedBytes > this.limits.expandedBytes || used + chunk.length > maxBytes)
        throw new ArchiveError("limit-exceeded", "実際の展開量が上限を超えています", name);
      if (used + chunk.length > entry.size) throw new ArchiveError("invalid-archive", "展開量がZIPの宣言サイズを超えています", name);
      output.set(chunk, used);
      used += chunk.length;
      for (const byte of chunk) crc = (crc >>> 8) ^ crcTable[(crc ^ byte) & 0xff]!;
    };
    try {
      if (entry.method === 0) {
        this.stats.compressedBytesFed += entry.compressedSize;
        receive(this.bytes.subarray(entry.start, entry.start + entry.compressedSize));
      } else {
        const inflater = new Inflate(receive);
        const end = entry.start + entry.compressedSize;
        if (!entry.compressedSize) throw new ArchiveError("invalid-archive", "圧縮データが空です", name);
        // 大きな画像で小チャンクごとの履歴バッファのコピーが増えすぎるのを防ぐ。
        // 小さい宣言サイズでは1KiBを維持し、サイズ偽装も早く停止する。
        const chunkBytes = entry.size < 65536 ? 1024 : 8192;
        for (let offset = entry.start; offset < end; ) {
          const next = Math.min(end, offset + chunkBytes);
          this.stats.compressedBytesFed += next - offset;
          inflater.push(this.bytes.subarray(offset, next), next === end);
          offset = next;
        }
      }
      if (used !== entry.size || (crc ^ 0xffffffff) >>> 0 !== entry.crc)
        throw new ArchiveError("invalid-archive", "部品の展開サイズまたはCRCが一致しません", name);
    } catch (error) {
      this.failed =
        error instanceof ArchiveError ? error : new ArchiveError("invalid-archive", `ZIPの展開に失敗しました: ${String(error)}`, name);
      throw this.failed;
    }
    this.cache.set(key, output);
    return output;
  }

  private index(): void {
    const bytes = this.bytes;
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const fail = (message: string): never => {
      throw new ArchiveError("invalid-archive", message);
    };
    const range = (offset: number, size: number, end = bytes.length) => {
      if (offset < 0 || size < 0 || offset + size > end) fail("ZIPのヘッダーまたはデータが切れています");
    };
    const u16 = (offset: number) => {
      range(offset, 2);
      return view.getUint16(offset, true);
    };
    const u32 = (offset: number) => {
      range(offset, 4);
      return view.getUint32(offset, true);
    };
    const extra = (offset: number, length: number) => {
      const end = offset + length;
      for (let at = offset; at < end; ) {
        range(at, 4, end);
        const id = u16(at),
          size = u16(at + 2);
        range(at + 4, size, end);
        if (id === 1) throw new ArchiveError("unsupported-format", "ZIP64には対応していません");
        at += 4 + size;
      }
    };
    let eocd = -1;
    for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 65557); i--) {
      if (u32(i) === 0x06054b50 && i + 22 + u16(i + 20) === bytes.length) {
        eocd = i;
        break;
      }
    }
    if (eocd < 0) fail("ZIPの終端レコードがありません");
    const count = u16(eocd + 10),
      size = u32(eocd + 12),
      start = u32(eocd + 16);
    if (count === 0xffff || size === 0xffffffff || start === 0xffffffff)
      throw new ArchiveError("unsupported-format", "ZIP64には対応していません");
    if (u16(eocd + 4) || u16(eocd + 6) || u16(eocd + 8) !== count)
      throw new ArchiveError("unsupported-format", "分割ZIPには対応していません");
    if (count > this.limits.files) throw new ArchiveError("limit-exceeded", "ZIP内のファイル数が上限を超えています");
    if (start + size !== eocd) fail("ZIPの中央ディレクトリの範囲が不正です");
    const names = new Set<string>();
    const spans: [number, number][] = [];
    let at = start;
    for (let i = 0; i < count; i++) {
      range(at, 46, eocd);
      if (u32(at) !== 0x02014b50) fail("ZIPの中央ディレクトリが不正です");
      const flags = u16(at + 8),
        method = u16(at + 10),
        crc = u32(at + 16);
      const compressedSize = u32(at + 20),
        originalSize = u32(at + 24);
      const nameLength = u16(at + 28),
        extraLength = u16(at + 30),
        commentLength = u16(at + 32),
        local = u32(at + 42);
      if (compressedSize === 0xffffffff || originalSize === 0xffffffff || local === 0xffffffff)
        throw new ArchiveError("unsupported-format", "ZIP64には対応していません");
      if (flags & ~0x080e || (method !== 0 && method !== 8) || u16(at + 34))
        throw new ArchiveError("unsupported-format", "ZIPの暗号化・圧縮方式に対応していません");
      range(at + 46, nameLength + extraLength + commentLength, eocd);
      const rawName = bytes.subarray(at + 46, at + 46 + nameLength);
      if (!(flags & 0x800) && rawName.some((byte) => byte >= 128))
        throw new ArchiveError("unsupported-format", "UTF-8以外のZIP部品名には対応していません");
      const decoded = utf8(rawName, "ZIP部品名");
      const directory = decoded.endsWith("/");
      const name = partName(directory ? decoded.slice(0, -1) : decoded);
      const key = partKey(name);
      if (names.has(key)) fail(`ZIP内の部品名が重複しています: ${name}`);
      names.add(key);
      extra(at + 46 + nameLength, extraLength);
      this.stats.declaredBytes += originalSize;
      if (this.stats.declaredBytes > this.limits.expandedBytes)
        throw new ArchiveError("limit-exceeded", "ZIPの宣言展開量が上限を超えています");
      range(local, 30, start);
      if (u32(local) !== 0x04034b50 || u16(local + 6) !== flags || u16(local + 8) !== method || u16(local + 26) !== nameLength)
        fail("ZIPのローカルヘッダーと中央ディレクトリが一致しません");
      const localExtra = u16(local + 28),
        dataStart = local + 30 + nameLength + localExtra;
      range(local + 30, nameLength + localExtra, start);
      if (rawName.some((byte, index) => byte !== bytes[local + 30 + index])) fail("ZIPの部品名がヘッダー間で一致しません");
      extra(local + 30 + nameLength, localExtra);
      for (const [offset, expected] of [
        [14, crc],
        [18, compressedSize],
        [22, originalSize],
      ] as const) {
        const actual = u32(local + offset);
        if (actual !== expected && (!(flags & 8) || actual !== 0)) fail("ZIPのサイズまたはCRCがヘッダー間で一致しません");
      }
      range(dataStart, compressedSize, start);
      let dataEnd = dataStart + compressedSize;
      if (flags & 8) {
        const descriptor = [0, 4].find(
          (skip) =>
            dataEnd + skip + 12 <= start &&
            (skip === 0 || u32(dataEnd) === 0x08074b50) &&
            u32(dataEnd + skip) === crc &&
            u32(dataEnd + skip + 4) === compressedSize &&
            u32(dataEnd + skip + 8) === originalSize,
        );
        if (descriptor === undefined) fail("ZIPのデータ記述子が一致しません");
        dataEnd += descriptor! + 12;
      }
      if (method === 0 && compressedSize !== originalSize) fail("非圧縮部品のサイズが一致しません");
      if (directory && originalSize) fail("ZIPディレクトリにデータが含まれています");
      spans.push([local, dataEnd]);
      if (!directory) this.entries.set(key, { name, method, start: dataStart, size: originalSize, compressedSize, crc });
      at += 46 + nameLength + extraLength + commentLength;
    }
    if (at !== eocd) fail("ZIPの中央ディレクトリの件数が一致しません");
    spans.sort((a, b) => a[0] - b[0]);
    for (let i = 1; i < spans.length; i++) if (spans[i]![0] < spans[i - 1]![1]) fail("ZIP部品のデータ領域が重なっています");
    this.stats.entries = count;
  }
}
