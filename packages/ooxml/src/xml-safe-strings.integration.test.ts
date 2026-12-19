// A document that passes validation must export to well-formed XML. XML 1.0 cannot hold most control characters, even
// as character references, and UTF-8 cannot encode a lone surrogate, so every string that reaches a PPTX part must
// exclude them in the schema. This test puts such characters into every string of rich documents and exports those
// that validation accepts, so a string field that reaches XML without the restriction fails here.
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type Deck,
  Editor,
  type Operation,
  setHeaderFooter,
  validateDeck,
} from "@ptica/extension-office/model";
import { SaxesParser } from "saxes";
import { describe, expect, it } from "vitest";
import { exportPptxParts } from "../../../tests/fixtures/office-sdk.ts";
import { officeExport } from "../../extension-office/src/pptx-profile.ts";
import { validation } from "../../extension-office/src/validation.ts";
import { authoringDeck } from "../examples/authoring-deck.ts";
import { bulletDeck } from "../examples/bullet-deck.ts";
import { chartKindsDeck } from "../examples/chart-kinds-deck.ts";
import { masterDeck } from "../examples/master-deck.ts";
import { deck as sampleDeck } from "../examples/sample-deck.ts";
import { smartArtDeck } from "../examples/smartart-deck.ts";
import { tableDeck } from "../examples/table-deck.ts";

const PNG = new Uint8Array([0x89, 0x50, 0x4e, 0x47]);
type Path = (string | number)[];

/** Every string value with its path. Keys of records are strings too, but they are written as names, not text. */
function strings(value: unknown, path: Path = [], out: [Path, string][] = []): [Path, string][] {
  if (typeof value === "string") out.push([path, value]);
  else if (value && typeof value === "object")
    for (const [key, item] of Object.entries(value)) strings(item, [...path, Array.isArray(value) ? Number(key) : key], out);
  return out;
}
/** Append text to the string at the path. */
function append(deck: unknown, path: Path, text: string): void {
  let target = deck as Record<string | number, unknown>;
  for (const key of path.slice(0, -1)) target = target[key] as Record<string | number, unknown>;
  target[path.at(-1)!] += text;
}
/**
 * Whether a host accepts the document: its model and the data of its extensions, as export checks them. The quick
 * schema check comes first, since describing the errors of a rejected string takes most of the time.
 */
const isValid = (deck: Deck) =>
  validation.checks.deck!(deck) &&
  ![...validateDeck(deck), ...officeExport.extensions!.diagnostics(deck)].some((d) => d.severity === "error");

// String.prototype.isWellFormed is ES2024, after the library these tests are checked against.
const LONE_SURROGATE = /[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/;

/** Problems in the XML parts of the exported document: characters XML forbids, and lone surrogates. */
async function xmlProblems(deck: Deck): Promise<string[]> {
  const problems: string[] = [];
  let parts: Map<string, unknown>;
  try {
    parts = (await exportPptxParts(deck, { resolveAsset: () => PNG })).data;
  } catch (e) {
    return [`export failed: ${e instanceof Error ? e.message : e}`];
  }
  for (const [part, data] of parts) {
    if (typeof data !== "string") continue;
    if (LONE_SURROGATE.test(data)) problems.push(`${part}: lone surrogate`);
    const parser = new SaxesParser({ xmlns: true });
    let error: string | undefined;
    parser.on("error", (e) => {
      error ??= e.message;
    });
    try {
      parser.write(data).close();
    } catch (e) {
      error ??= String(e);
    }
    if (error) problems.push(`${part}: ${error}`);
  }
  return problems;
}

/** Strings that the example documents lack: section names, footer and date frames, a font name and a link. */
function headerFooterDeck(): Deck {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s1"), createSlide("s2"));
  const editor = new Editor(deck);
  const commit = (operations: Operation[]) => {
    const result = editor.transact({ operations });
    if (!result.ok) throw new Error(result.errors.map((d) => d.message).join(" / "));
  };
  commit(
    setHeaderFooter(editor.deck, { footer: { enabled: true, text: "Footer" }, date: { enabled: true, mode: "fixed", text: "2026-12-12" } }),
  );
  const sections = [
    { id: "intro", name: "Intro", slideIds: ["s1"] },
    { id: "body", name: "Body", slideIds: ["s2"] },
  ];
  commit([{ type: "setDeckProps", props: { sections } }]);
  const style = {
    fonts: { latin: { kind: "name", value: "Arial" }, eastAsian: { kind: "name", value: "Yu Gothic" } },
    link: { url: "https://example.com/" },
  } as const;
  const text = createTextBox(
    "text",
    createFrame(0, 0, 3000000, 1000000),
    createTextBody([createParagraph([createTextRun("Link", style)])]),
  );
  commit([{ type: "insertElement", slideId: "s1", parentId: null, index: 0, element: text }]);
  return editor.deck;
}

const decks: Record<string, () => Deck> = {
  headerFooter: headerFooterDeck,
  sample: () => structuredClone(sampleDeck),
  authoring: authoringDeck,
  bullet: bulletDeck,
  chart: chartKindsDeck,
  master: masterDeck,
  smartArt: () => smartArtDeck(),
  table: tableDeck,
};

describe("strings that pass validation export to well-formed XML", () => {
  it.each(
    Object.keys(decks).flatMap((name) => [
      [name, "a control character", "\u0001"],
      [name, "a lone surrogate", "\uD800"],
    ]),
  )("%s deck with %s", async (name, _, bad) => {
    const deck = decks[name]!();
    expect(isValid(deck)).toBe(true);
    // One string for each path with its indices removed keeps the number of validations small.
    const seen = new Set<string>();
    const accepted: Path[] = [];
    for (const [path] of strings(deck)) {
      const shape = path.map((key) => (typeof key === "number" ? "#" : key)).join(".");
      if (seen.has(shape)) continue;
      seen.add(shape);
      const copy = structuredClone(deck);
      append(copy, path, bad);
      if (isValid(copy)) accepted.push(path);
    }
    const injected = structuredClone(deck);
    for (const path of accepted) append(injected, path, bad);
    if (!isValid(injected) || (await xmlProblems(injected)).length === 0) return;
    // Name the fields that break the XML, one at a time.
    const broken = accepted.filter(async (path) => {
      const copy = structuredClone(deck);
      append(copy, path, bad);
      return (await xmlProblems(copy)).length > 0;
    });
    expect(broken.map((path) => path.join("."))).toEqual([]);
  });
});
