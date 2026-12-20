// Documents damaged by another program or a broken transfer: loading either gives a document that an Editor opens and
// that saves again, or fails with an OperationError whose code and message say why. It never fails with a TypeError of the
// loader itself.
import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createImage,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  Editor,
  OperationError,
  validateDeck,
} from "@ptica/core";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { type DocumentData, loadDocument, loadTemplateSet, saveDocument } from "./index.ts";

function rng(seed: number) {
  return () => {
    seed = (seed * 1664525 + 1013904223) >>> 0;
    return seed / 2 ** 32;
  };
}

const deck = createEmptyDeck();
deck.assets.push({ id: "image", kind: "image", uri: "asset:image", mimeType: "image/png", pixelWidth: 2, pixelHeight: 2 });
deck.slides.push(
  createSlide("s1", [
    createTextBox("text", createFrame(0, 0, 1000000, 500000), createTextBody([createParagraph([createTextRun("hello")])])),
    createGroup("group", [createShape("rect", "rect", createFrame(0, 0, 100000, 100000))]),
    createImage("picture", "image", createFrame(0, 600000, 100000, 100000)),
    createTable("table", createFrame(0, 800000, 1000000, 1000000), 2, 2),
  ]),
);
const saved = saveDocument(deck, { image: new Uint8Array([137, 80, 78, 71]) });
const parts = unzipSync(saved);
const original = loadDocument(saved);
const manifest = JSON.parse(strFromU8(parts["document.json"]!)) as { deck: unknown };

/** An archive whose document.json holds this text. */
const withManifest = (text: string) => zipSync({ ...parts, "document.json": strToU8(text) }, { level: 0 });

/** The codes of the reasons that loading refuses a file for. */
const REFUSALS = [
  "invalid-archive",
  "invalid-encoding",
  "invalid-part-path",
  "limit-exceeded",
  "missing-part",
  "missing-media",
  "unsupported-format",
  "invalid-document",
  "unsupported-schema-version",
];

/**
 * Load the bytes and check the outcome. A refusal is an OperationError with the code of its reason and a message that
 * matches `refusal`. Returns the document when it loaded.
 */
function check(bytes: Uint8Array, refusal: RegExp): DocumentData | undefined {
  let loaded: DocumentData | undefined;
  let failure: unknown;
  try {
    loaded = loadDocument(bytes);
  } catch (error) {
    failure = error;
  }
  if (!loaded) {
    expect(failure).toBeInstanceOf(OperationError);
    expect(REFUSALS).toContain((failure as OperationError).code);
    expect((failure as Error).message).toMatch(refusal);
    return undefined;
  }
  expect(validateDeck(loaded.deck).filter((d) => d.severity === "error")).toEqual([]);
  expect(() => new Editor(loaded.deck)).not.toThrow();
  expect(loadDocument(saveDocument(loaded.deck, loaded.images)).deck).toEqual(loaded.deck);
  return loaded;
}

type Path = (string | number)[];
function paths(value: unknown, at: Path = [], out: Path[] = []): Path[] {
  if (at.length) out.push(at);
  if (value && typeof value === "object")
    for (const [key, child] of Object.entries(value)) paths(child, [...at, Array.isArray(value) ? Number(key) : key], out);
  return out;
}

describe("loading a damaged document", () => {
  it("opens or refuses a document whose values another program changed", () => {
    const rand = rng(4242);
    const pick = <T>(items: readonly T[]): T => items[Math.floor(rand() * items.length)]!;
    // Values of the same type usually leave a valid document; other values usually break it.
    const sameType = (value: unknown): unknown =>
      typeof value === "number"
        ? pick([0, 1, -1, 12700, 2 ** 31, value * 2])
        : typeof value === "string"
          ? pick(["", "x", "あ", "__proto__", `${value}${value}`])
          : typeof value === "boolean"
            ? !value
            : value;
    const otherValues: unknown[] = [null, -1, 1e308, 0.5, "", "__proto__", [], {}, true];
    let loaded = 0;
    let refused = 0;
    for (let trial = 0; trial < 100; trial++) {
      const document = structuredClone(manifest);
      for (let k = 1 + Math.floor(rand() * 2); k > 0; k--) {
        const path = pick(paths(document.deck));
        let parent = document.deck as Record<string | number, unknown>;
        for (const key of path.slice(0, -1)) parent = parent[key] as Record<string | number, unknown>;
        const key = path.at(-1)!;
        const choice = rand();
        if (choice < 0.5) parent[key] = sameType(parent[key]);
        else if (choice < 0.6 && !Array.isArray(parent)) delete parent[key];
        else if (choice < 0.65) {
          let nested: unknown = 1;
          for (let depth = 0; depth < 300; depth++) nested = { a: nested };
          parent[key] = nested;
        } else parent[key] = structuredClone(pick(otherValues));
      }
      if (check(withManifest(JSON.stringify(document)), /^(Invalid document: |Unsupported document )/)) loaded++;
      else refused++;
    }
    expect(loaded).toBeGreaterThan(5);
    expect(refused).toBeGreaterThan(5);
  });

  it("refuses an archive with changed bytes, or reads it as it was saved", () => {
    const rand = rng(77);
    for (let trial = 0; trial < 100; trial++) {
      const damaged = saved.slice();
      for (let k = 1 + Math.floor(rand() * 3); k > 0; k--) damaged[Math.floor(rand() * damaged.length)] = Math.floor(rand() * 256);
      // The archive checks refuse it, or the document checks when the damage reaches document.json.
      const loaded = check(damaged, /^(The |Failed to expand the ZIP: |Missing |Invalid |Unsupported |ZIP )(?!.*\bError:)/);
      if (loaded) expect(loaded).toEqual(original);
    }
  });

  it("refuses crafted JSON with the check that each case reaches", () => {
    const text = JSON.stringify(manifest);
    expect(() => loadDocument(withManifest(text.replace('"deck":{', '"deck":{"__proto__":{"polluted":true},')))).toThrow(
      "Invalid document: Unknown property: __proto__",
    );
    expect(() =>
      loadDocument(withManifest(text.replace('"slides":[{', '"slides":[{"constructor":{"prototype":{"polluted":true}},'))),
    ).toThrow("Invalid document: Unknown property: constructor");
    expect(Object.prototype).not.toHaveProperty("polluted");

    let nested: unknown = 1;
    for (let depth = 0; depth < 1000; depth++) nested = { a: nested };
    const deep = structuredClone(manifest) as { deck: { metadata?: unknown } };
    deep.deck.metadata = { "x:deep": nested };
    expect(() => loadDocument(withManifest(JSON.stringify(deep)))).toThrow(
      /^Invalid document: Metadata must be JSON with at most 128 levels/,
    );

    for (const broken of ['{"format":"ptica",', "\u{FFFD}{}", ""])
      expect(() => loadDocument(withManifest(broken))).toThrow(/^Invalid document: document\.json is not valid JSON\. /);
    expect(() => loadDocument(zipSync({ ...parts, "document.json": new Uint8Array([0x7b, 0xff, 0xfe, 0x7d]) }))).toThrow(
      /^Invalid document: document\.json is not valid JSON\. /,
    );
    expect(() => loadTemplateSet(zipSync({ ...parts, "template-set.json": strToU8("{") }))).toThrow(
      /^Invalid document: template-set\.json is not valid JSON\. /,
    );
    expect(() => loadDocument(withManifest(JSON.stringify({ format: "ptica", version: 2, deck: manifest.deck })))).toThrow(
      "Unsupported document file format.",
    );
  });
});
