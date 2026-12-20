// Reads ZIP archives for the readers of slide documents and PPTX files, which must reject malformed and oversized
// input before it costs memory or time. Each reader keeps the rules of its own format (which entry names are valid,
// whether names ignore case, which errors to throw) and shares the checks of the archive here. The writers share
// writeZip, which keeps their output deterministic.

import { Inflate, strFromU8, strToU8, zipSync } from "fflate";

/** The entries of an archive to write, by name. An entry with level 0 is stored without compression, as an image is. */
export type ZipEntries = Record<string, Uint8Array | [Uint8Array, { level: 0 | 6 }]>;

/** Writes a ZIP archive whose bytes depend only on its entries: every entry has the same modification time. */
export function writeZip(entries: ZipEntries): Uint8Array {
  // ZIP stores local calendar fields, so construct midnight in the current time zone.
  return zipSync(entries, { mtime: new Date(1980, 0, 1) });
}

/** Why reading an archive failed. A reader turns the code into the error of its format. */
export type ZipErrorCode = "limit-exceeded" | "unsupported-format" | "invalid-archive" | "invalid-encoding" | "missing-part";

export interface ZipLimits {
  /** The most bytes of the archive itself. */
  compressedBytes: number;
  /** The most bytes of all entries together, as declared and as expanded. */
  expandedBytes: number;
  /** The most entries. */
  files: number;
}

export interface ZipReaderOptions {
  limits: ZipLimits;
  /** The format, as messages name it: "PPTX", "document". */
  format: string;
  /**
   * Check the name of an entry, without the slash that ends a directory, and return the name that the format uses for
   * it. Throw for a name that the format does not allow.
   */
  entryName(name: string): string;
  /** The key that finds an entry: names with the same key are the same entry. The name itself by default. */
  entryKey?(name: string): string;
  /** The error to throw. part is the entry that the error is about. */
  error(code: ZipErrorCode, message: string, part?: string): Error;
}

interface Entry {
  name: string;
  /** The name as the archive stores it. */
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

/**
 * Reads the entries of a ZIP archive. It indexes the central directory once, when it is created, and checks the
 * headers, sizes and names of every entry then. It expands an entry when it is read, checks its size and CRC, and keeps
 * the result. After an entry fails to expand, every read throws the same error.
 */
export class ZipReader {
  readonly limits: ZipLimits;
  readonly stats = { entries: 0, declaredBytes: 0, expandedBytes: 0, reads: 0, compressedBytesFed: 0 };
  readonly #bytes: Uint8Array;
  readonly #options: ZipReaderOptions;
  readonly #entries = new Map<string, Entry>();
  readonly #cache = new Map<string, Uint8Array>();
  /** The errors this reader created, which it throws as they are. */
  readonly #errors = new WeakSet<Error>();
  #failed: Error | undefined;

  constructor(bytes: Uint8Array, options: ZipReaderOptions) {
    this.#bytes = bytes;
    this.#options = options;
    this.limits = options.limits;
    if (bytes.length > this.limits.compressedBytes)
      throw this.#error("limit-exceeded", `The compressed ${options.format} size exceeds the limit.`);
    if (bytes[0] === 0xd0 && bytes[1] === 0xcf)
      throw this.#error("unsupported-format", "Encrypted Office files and the legacy PPT format are not supported.");
    this.#index();
  }

  /** The names of the entries, without directories, in the order of the archive. */
  names(): string[] {
    return [...this.#entries.values()].map((entry) => entry.name);
  }
  has(name: string): boolean {
    return this.#entries.has(this.#key(name));
  }
  /** The name of the entry that name finds, as the archive spells it. */
  canonicalName(name: string): string | undefined {
    return this.#entries.get(this.#key(name))?.name;
  }
  /** The name that the archive stores for an entry, before the format's rules turned it into the entry's name. */
  zipName(name: string): string | undefined {
    return this.#entries.get(this.#key(name))?.zipName;
  }

  read(name: string, maxBytes = this.limits.expandedBytes): Uint8Array {
    if (this.#failed) throw this.#failed;
    const key = this.#key(name);
    const entry = this.#entries.get(key);
    if (!entry) throw this.#error("missing-part", `Missing part: ${name}`, name);
    if (entry.size > maxBytes) throw this.#error("limit-exceeded", "The part size exceeds the limit.", name);
    const cached = this.#cache.get(key);
    if (cached) return cached;
    this.stats.reads++;
    let used = 0;
    let crc = 0xffffffff;
    const output = new Uint8Array(entry.size);
    const receive = (chunk: Uint8Array) => {
      // Stop data that lies about its size before the next compressed chunk goes in.
      this.stats.expandedBytes += chunk.length;
      if (this.stats.expandedBytes > this.limits.expandedBytes || used + chunk.length > maxBytes)
        throw this.#error("limit-exceeded", "The actual expanded size exceeds the limit.", name);
      if (used + chunk.length > entry.size)
        throw this.#error("invalid-archive", "The expanded size exceeds the size declared in the ZIP.", name);
      output.set(chunk, used);
      used += chunk.length;
      for (const byte of chunk) crc = (crc >>> 8) ^ crcTable[(crc ^ byte) & 0xff]!;
    };
    try {
      if (entry.method === 0) {
        this.stats.compressedBytesFed += entry.compressedSize;
        receive(this.#bytes.subarray(entry.start, entry.start + entry.compressedSize));
      } else {
        const inflater = new Inflate(receive);
        const end = entry.start + entry.compressedSize;
        if (!entry.compressedSize) throw this.#error("invalid-archive", "The compressed data is empty.", name);
        // Larger chunks keep large images from copying the history buffer for every small chunk. Small declared sizes
        // keep 1 KiB chunks, which also stop a lying size sooner.
        const chunkBytes = entry.size < 65536 ? 1024 : 8192;
        for (let offset = entry.start; offset < end; ) {
          const next = Math.min(end, offset + chunkBytes);
          this.stats.compressedBytesFed += next - offset;
          inflater.push(this.#bytes.subarray(offset, next), next === end);
          offset = next;
        }
      }
      if (used !== entry.size || (crc ^ 0xffffffff) >>> 0 !== entry.crc)
        throw this.#error("invalid-archive", "The expanded size or CRC of the part does not match.", name);
    } catch (error) {
      this.#failed =
        error instanceof Error && this.#errors.has(error)
          ? error
          : this.#error("invalid-archive", `Failed to expand the ZIP: ${error instanceof Error ? error.message : String(error)}`, name);
      throw this.#failed;
    }
    this.#cache.set(key, output);
    return output;
  }

  #key(name: string): string {
    return this.#options.entryKey ? this.#options.entryKey(name) : name;
  }
  #error(code: ZipErrorCode, message: string, part?: string): Error {
    const error = this.#options.error(code, message, part);
    this.#errors.add(error);
    return error;
  }

  #index(): void {
    const bytes = this.#bytes;
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const fail = (message: string): never => {
      throw this.#error("invalid-archive", message);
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
        if (id === 1) throw this.#error("unsupported-format", "ZIP64 is not supported.");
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
    if (count === 0xffff || size === 0xffffffff || start === 0xffffffff) throw this.#error("unsupported-format", "ZIP64 is not supported.");
    if (u16(eocd + 4) || u16(eocd + 6) || u16(eocd + 8) !== count)
      throw this.#error("unsupported-format", "Split ZIP archives are not supported.");
    if (count > this.limits.files) throw this.#error("limit-exceeded", "The number of files in the ZIP exceeds the limit.");
    if (start + size !== eocd) fail("The ZIP central directory range is invalid.");
    const keys = new Set<string>();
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
        throw this.#error("unsupported-format", "ZIP64 is not supported.");
      if (flags & ~0x080e || (method !== 0 && method !== 8) || u16(at + 34))
        throw this.#error("unsupported-format", "The ZIP encryption or compression method is not supported.");
      range(at + 46, nameLength + extraLength + commentLength, eocd);
      const rawName = bytes.subarray(at + 46, at + 46 + nameLength);
      if (!(flags & 0x800) && rawName.some((byte) => byte >= 128)) throw this.#error("unsupported-format", "ZIP part names must be UTF-8.");
      const zipName = strFromU8(rawName);
      // A malformed sequence decodes to U+FFFD, which encodes to other bytes.
      const encoded = strToU8(zipName);
      if (encoded.length !== rawName.length || encoded.some((byte, index) => byte !== rawName[index]))
        throw this.#error("invalid-encoding", "A ZIP part name is not valid UTF-8.");
      const directory = zipName.endsWith("/");
      const name = this.#options.entryName(directory ? zipName.slice(0, -1) : zipName);
      const key = this.#key(name);
      if (keys.has(key)) fail(`Duplicate part name in the ZIP: ${name}`);
      keys.add(key);
      extra(at + 46 + nameLength, extraLength);
      this.stats.declaredBytes += originalSize;
      if (this.stats.declaredBytes > this.limits.expandedBytes)
        throw this.#error("limit-exceeded", "The declared expanded size of the ZIP exceeds the limit.");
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
      if (!directory) this.#entries.set(key, { name, zipName, method, start: dataStart, size: originalSize, compressedSize, crc });
      at += 46 + nameLength + extraLength + commentLength;
    }
    if (at !== eocd) fail("The ZIP central directory entry count does not match.");
    spans.sort((a, b) => a[0] - b[0]);
    for (let i = 1; i < spans.length; i++) if (spans[i]![0] < spans[i - 1]![1]) fail("ZIP part data ranges overlap.");
    this.stats.entries = count;
  }
}
