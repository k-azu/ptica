import { strToU8, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { type ZipErrorCode, ZipReader, type ZipReaderOptions } from "./index.ts";

class TestError extends Error {
  readonly code: ZipErrorCode;
  readonly part: string | undefined;
  constructor(code: ZipErrorCode, message: string, part?: string) {
    super(message);
    this.code = code;
    this.part = part;
  }
}
const limits = { compressedBytes: 1 << 20, expandedBytes: 1 << 20, files: 100 };
const options = (overrides: Partial<ZipReaderOptions> = {}): ZipReaderOptions => ({
  limits,
  format: "test",
  entryName: (name) => name,
  error: (code, message, part) => new TestError(code, message, part),
  ...overrides,
});
const zip = (files: Record<string, string | Uint8Array>, level: 0 | 6 = 6) =>
  zipSync(Object.fromEntries(Object.entries(files).map(([name, data]) => [name, typeof data === "string" ? strToU8(data) : data])), {
    level,
  });
const thrown = (run: () => unknown): TestError => {
  try {
    run();
  } catch (error) {
    if (error instanceof TestError) return error;
    throw error;
  }
  throw new Error("Nothing was thrown.");
};
/** The offset of the central directory, from the end of central directory record of an archive without a comment. */
const central = (bytes: Uint8Array) => new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength).getUint32(bytes.length - 6, true);

describe("ZipReader", () => {
  it("finds entries by the key of the format and keeps the names that the archive stores", () => {
    const reader = new ZipReader(
      zip({ "dir/": new Uint8Array(), "dir/A%20b.xml": "<a/>" }),
      options({ entryName: (name) => decodeURIComponent(name), entryKey: (name) => name.toLowerCase() }),
    );
    expect(reader.names()).toEqual(["dir/A b.xml"]);
    expect(reader.has("DIR/a B.XML")).toBe(true);
    expect(reader.canonicalName("dir/a b.xml")).toBe("dir/A b.xml");
    expect(reader.zipName("dir/a b.xml")).toBe("dir/A%20b.xml");
    expect(reader.read("DIR/A B.XML")).toBe(reader.read("dir/A b.xml"));
    expect(reader.stats.reads).toBe(1);
  });

  it("throws the errors of the format, with the code and the part", () => {
    const reader = new ZipReader(zip({ "a.xml": "<a/>" }), options());
    expect(thrown(() => reader.read("b.xml"))).toMatchObject({ code: "missing-part", part: "b.xml" });
    expect(thrown(() => reader.read("a.xml", 2))).toMatchObject({ code: "limit-exceeded", part: "a.xml" });
    expect(thrown(() => new ZipReader(zip({ "a.xml": "<a/>" }), options({ limits: { ...limits, compressedBytes: 10 } })))).toMatchObject({
      code: "limit-exceeded",
      message: "The compressed test size exceeds the limit.",
    });
    expect(thrown(() => new ZipReader(new Uint8Array([0xd0, 0xcf, 0x11, 0xe0]), options())).code).toBe("unsupported-format");
    expect(thrown(() => new ZipReader(new Uint8Array(30), options())).code).toBe("invalid-archive");
  });

  it("rejects names that the format rejects and names that two entries share", () => {
    const invalid = new Error("Invalid name.");
    expect(
      () =>
        new ZipReader(
          zip({ "../a.xml": "<a/>" }),
          options({
            entryName: () => {
              throw invalid;
            },
          }),
        ),
    ).toThrow(invalid);
    const twice = thrown(() => new ZipReader(zip({ "a.xml": "1", "A.XML": "2" }), options({ entryKey: (name) => name.toLowerCase() })));
    expect(twice).toMatchObject({ code: "invalid-archive", message: "Duplicate part name in the ZIP: A.XML" });
  });

  it("rejects a name that is not valid UTF-8", () => {
    const bytes = zip({ "ab.xml": "<a/>" });
    const at = central(bytes);
    // Mark the name as UTF-8 in both headers and put an invalid byte in it.
    for (const [flags, name] of [
      [6, 30],
      [at + 8, at + 46],
    ] as const) {
      const view = new DataView(bytes.buffer, bytes.byteOffset);
      view.setUint16(flags, view.getUint16(flags, true) | 0x800, true);
      bytes[name] = 0xff;
    }
    expect(thrown(() => new ZipReader(bytes, options())).code).toBe("invalid-encoding");
  });

  it("checks the declared sizes before reading and the CRC after, then keeps failing", () => {
    const declared = thrown(
      () => new ZipReader(zip({ "a.bin": new Uint8Array(600) }), options({ limits: { ...limits, expandedBytes: 512 } })),
    );
    expect(declared).toMatchObject({ code: "limit-exceeded", message: "The declared expanded size of the ZIP exceeds the limit." });
    const bytes = zip({ "a.xml": "<a>hello</a>", "b.xml": "<b/>" }, 0);
    // Change one stored byte, so that the CRC no longer matches.
    const stored = 30 + "a.xml".length + 1;
    bytes[stored] = bytes[stored]! ^ 1;
    const reader = new ZipReader(bytes, options());
    const failure = thrown(() => reader.read("a.xml"));
    expect(failure).toMatchObject({ code: "invalid-archive", part: "a.xml" });
    expect(failure.message).toMatch(/CRC/);
    expect(() => reader.read("b.xml")).toThrow(failure);
  });

  it("fails on damaged archives only with the errors of the format, and reads an archive it accepts as it was written", () => {
    let seed = 9001;
    const rand = () => {
      seed = (seed * 1664525 + 1013904223) >>> 0;
      return seed / 2 ** 32;
    };
    const files = {
      "stored.txt": strToU8("stored body"),
      "a.txt": strToU8("hello world ".repeat(4)),
      "nested/b.json": strToU8('{"ok":true}'),
      "c.bin": new Uint8Array(300).map((_, i) => (i * 7) & 255),
    };
    const valid = zipSync({ ...files, "stored.txt": [files["stored.txt"], { level: 0 }] });
    const codes = new Set<ZipErrorCode>();
    let accepted = 0;
    const open = (bytes: Uint8Array) => {
      try {
        const reader = new ZipReader(bytes, options());
        const read = Object.fromEntries(reader.names().map((name) => [name, reader.read(name)]));
        // A damaged archive that still opens gives back what was written: the checks do not let a changed byte through.
        expect(read).toEqual(files);
        accepted++;
      } catch (error) {
        if (!(error instanceof TestError)) throw error;
        // The message reads as a sentence: a cause from the decompressor adds its text without its class name.
        expect(error.message).not.toMatch(/\bError:/);
        codes.add(error.code);
      }
    };
    for (let i = 0; i < 300; i++) open(new Uint8Array(Math.floor(rand() * 300)).map(() => Math.floor(rand() * 256)));
    for (let length = 0; length < valid.length; length++) open(valid.subarray(0, length));
    for (let i = 0; i < 1500; i++) {
      const damaged = valid.slice();
      for (let k = 1 + Math.floor(rand() * 4); k > 0; k--) damaged[Math.floor(rand() * damaged.length)] = Math.floor(rand() * 256);
      open(damaged);
    }
    expect(accepted).toBeGreaterThan(0);
    expect([...codes].sort()).toEqual(["invalid-archive", "limit-exceeded", "unsupported-format"]);
  });
});
