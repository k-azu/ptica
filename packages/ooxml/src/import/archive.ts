import { Inflate, type Zippable } from "fflate";
import { zipParts } from "../package.ts";
import { PptxImportError } from "./diagnostics.ts";
import { utf8 } from "./encoding.ts";
import { type ImportLimits, importLimits } from "./limits.ts";
import { partKey, partName } from "./paths.ts";

interface Entry {
  name: string;
  zipName: string;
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
export class PptxArchive {
  readonly limits: ImportLimits;
  readonly stats = { entries: 0, declaredBytes: 0, expandedBytes: 0, reads: 0, compressedBytesFed: 0 };
  private readonly entries = new Map<string, Entry>();
  private readonly cache = new Map<string, Uint8Array>();
  private failed: PptxImportError | undefined;
  private readonly bytes: Uint8Array;

  constructor(bytes: Uint8Array, options: Partial<ImportLimits> = {}) {
    this.bytes = bytes;
    this.limits = importLimits(options);
    if (bytes.length > this.limits.compressedBytes)
      throw new PptxImportError("limit-exceeded", "The compressed PPTX size exceeds the limit.");
    if (bytes[0] === 0xd0 && bytes[1] === 0xcf)
      throw new PptxImportError("unsupported-format", "Encrypted Office files and the legacy PPT format are not supported.");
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
    if (!entry) throw new PptxImportError("missing-part", `Missing part: ${name}`, name);
    if (entry.size > maxBytes) throw new PptxImportError("limit-exceeded", "The part size exceeds the limit.", name);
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
        throw new PptxImportError("limit-exceeded", "The actual expanded size exceeds the limit.", name);
      if (used + chunk.length > entry.size)
        throw new PptxImportError("invalid-archive", "The expanded size exceeds the size declared in the ZIP.", name);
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
        if (!entry.compressedSize) throw new PptxImportError("invalid-archive", "The compressed data is empty.", name);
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
        throw new PptxImportError("invalid-archive", "The expanded size or CRC of the part does not match.", name);
    } catch (error) {
      this.failed =
        error instanceof PptxImportError
          ? error
          : new PptxImportError("invalid-archive", `Failed to expand the ZIP: ${String(error)}`, name);
      throw this.failed;
    }
    this.cache.set(key, output);
    return output;
  }

  /** 置換する部品以外は、元のZIP内の名前と内容を保持する。 */
  withPart(name: string, data: Uint8Array): Uint8Array {
    const key = partKey(name);
    if (!this.entries.has(key)) throw new PptxImportError("missing-part", "The part to replace does not exist.", name);
    const files: Zippable = Object.create(null);
    for (const [id, entry] of this.entries) files[entry.zipName] = id === key ? data : this.read(entry.name);
    return zipParts(files);
  }

  private index(): void {
    const bytes = this.bytes;
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const fail = (message: string): never => {
      throw new PptxImportError("invalid-archive", message);
    };
    const range = (offset: number, size: number, end = bytes.length) => {
      if (offset < 0 || size < 0 || offset + size > end) fail("The ZIP header or data is truncated.");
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
        if (id === 1) throw new PptxImportError("unsupported-format", "ZIP64 is not supported.");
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
    if (eocd < 0) fail("The ZIP end of central directory record is missing.");
    const count = u16(eocd + 10),
      size = u32(eocd + 12),
      start = u32(eocd + 16);
    if (count === 0xffff || size === 0xffffffff || start === 0xffffffff)
      throw new PptxImportError("unsupported-format", "ZIP64 is not supported.");
    if (u16(eocd + 4) || u16(eocd + 6) || u16(eocd + 8) !== count)
      throw new PptxImportError("unsupported-format", "Split ZIP archives are not supported.");
    if (count > this.limits.files) throw new PptxImportError("limit-exceeded", "The number of files in the ZIP exceeds the limit.");
    if (start + size !== eocd) fail("The ZIP central directory range is invalid.");
    const names = new Set<string>();
    const spans: [number, number][] = [];
    let at = start;
    for (let i = 0; i < count; i++) {
      range(at, 46, eocd);
      if (u32(at) !== 0x02014b50) fail("The ZIP central directory is invalid.");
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
        throw new PptxImportError("unsupported-format", "ZIP64 is not supported.");
      if (flags & ~0x080e || (method !== 0 && method !== 8) || u16(at + 34))
        throw new PptxImportError("unsupported-format", "The ZIP encryption or compression method is not supported.");
      range(at + 46, nameLength + extraLength + commentLength, eocd);
      const rawName = bytes.subarray(at + 46, at + 46 + nameLength);
      if (!(flags & 0x800) && rawName.some((byte) => byte >= 128))
        throw new PptxImportError("unsupported-format", "ZIP part names must be UTF-8.");
      const decoded = utf8(rawName, "ZIP part name");
      const directory = decoded.endsWith("/");
      const name = partName(directory ? decoded.slice(0, -1) : decoded);
      const key = partKey(name);
      if (names.has(key)) fail(`Duplicate part name in the ZIP: ${name}`);
      names.add(key);
      extra(at + 46 + nameLength, extraLength);
      this.stats.declaredBytes += originalSize;
      if (this.stats.declaredBytes > this.limits.expandedBytes)
        throw new PptxImportError("limit-exceeded", "The declared expanded size of the ZIP exceeds the limit.");
      range(local, 30, start);
      if (u32(local) !== 0x04034b50 || u16(local + 6) !== flags || u16(local + 8) !== method || u16(local + 26) !== nameLength)
        fail("The ZIP local header does not match the central directory.");
      const localExtra = u16(local + 28),
        dataStart = local + 30 + nameLength + localExtra;
      range(local + 30, nameLength + localExtra, start);
      if (rawName.some((byte, index) => byte !== bytes[local + 30 + index])) fail("The ZIP part name differs between headers.");
      extra(local + 30 + nameLength, localExtra);
      for (const [offset, expected] of [
        [14, crc],
        [18, compressedSize],
        [22, originalSize],
      ] as const) {
        const actual = u32(local + offset);
        if (actual !== expected && (!(flags & 8) || actual !== 0)) fail("The ZIP size or CRC differs between headers.");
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
        if (descriptor === undefined) fail("The ZIP data descriptor does not match.");
        dataEnd += descriptor! + 12;
      }
      if (method === 0 && compressedSize !== originalSize) fail("The size of a stored part does not match.");
      if (directory && originalSize) fail("A ZIP directory entry contains data.");
      spans.push([local, dataEnd]);
      if (!directory) this.entries.set(key, { name, zipName: decoded, method, start: dataStart, size: originalSize, compressedSize, crc });
      at += 46 + nameLength + extraLength + commentLength;
    }
    if (at !== eocd) fail("The ZIP central directory entry count does not match.");
    spans.sort((a, b) => a[0] - b[0]);
    for (let i = 1; i < spans.length; i++) if (spans[i]![0] < spans[i - 1]![1]) fail("ZIP part data ranges overlap.");
    this.stats.entries = count;
  }
}
