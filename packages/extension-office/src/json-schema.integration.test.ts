import { readFileSync } from "node:fs";
import { SCHEMA_VERSION } from "@ptica/core/schema";
import { Ajv2020 } from "ajv/dist/2020.js";
import { Type } from "typebox";
import { describe, expect, it } from "vitest";
import { jsonSchemaOf } from "./app-api.ts";
import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createImage,
  createLine,
  createParagraph,
  createShape,
  createSlide,
  createTemplateSet,
  createTextBody,
  createTextBox,
  createTextRun,
  type Deck,
  deckJsonSchema,
  templateSetJsonSchema,
  validateDeck,
} from "./model.ts";

// Compiles the published JSON Schemas with Ajv as an independent validator.
// It takes over a second in a full run, so give it room under concurrent load.
const HEAVY_TEST_TIMEOUT = 15_000;

const committed = JSON.parse(readFileSync(new URL(`../schema/deck.v${SCHEMA_VERSION}.schema.json`, import.meta.url), "utf8"));

it("テンプレートセットのJSON Schemaを再生成でき、独立した検証器でも検証できる", { timeout: HEAVY_TEST_TIMEOUT }, () => {
  const schema = JSON.parse(readFileSync(new URL("../schema/template-set.v2.schema.json", import.meta.url), "utf8"));
  expect(schema).toEqual(templateSetJsonSchema());
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  const set = createTemplateSet(deck, "セット", [{ slideId: "s", name: "表紙" }]);
  const validate = new Ajv2020({ strict: false }).compile(schema);
  expect(validate(set), JSON.stringify(validate.errors)).toBe(true);
  expect(validate({ ...set, version: set.version + 1 })).toBe(false);
});

function fullDeck(): Deck {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "img", kind: "image", mimeType: "image/png", uri: "memory:img", pixelWidth: 10, pixelHeight: 10 });
  const run = createTextRun("リンク", { link: { url: "https://example.com" }, color: { kind: "rgb", value: "C00000", alpha: 50000 } });
  const para = createParagraph([run, { type: "break", style: run.style }], {
    bullet: { kind: "char", char: "•", size: 100000 },
    lineSpacing: { kind: "points", value: 2400 },
  });
  deck.slides.push(
    createSlide("s1", [
      createTextBox("t", createFrame(0, 0, 100, 100), createTextBody([para], { autofit: { kind: "shrinkText" } })),
      createShape("r", "roundRect", createFrame(0, 0, 100, 100), { adjustments: { adj: 10000 } }),
      createShape("curve", "rect", createFrame(0, 0, 100, 100), {
        customGeometry: {
          adjustments: [["bend", "val 20"]],
          guides: [],
          handles: [],
          connections: [["l", "t", "3cd4"]],
          rect: ["l", "t", "r", "b"],
          paths: [
            {
              w: "100",
              h: "100",
              commands: [
                ["moveTo", "0", "0"],
                ["quadBezTo", "bend", "50", "100", "100"],
              ],
            },
          ],
        },
      }),
      createGroup("g", [
        createLine("l", { x: 0, y: 0 }, { x: 10, y: 10 }, { arrow: true }),
        createImage("i", "img", createFrame(0, 0, 1, 1)),
      ]),
    ]),
  );
  return deck;
}

describe(`deck.v${SCHEMA_VERSION}.schema.json`, () => {
  it("is up to date (run `pnpm gen-schema` to regenerate)", () => {
    expect(committed).toEqual(deckJsonSchema());
  });

  // 生成した JSON Schema を TypeBox 以外の実装（Ajv）で検証し、言語に依存しない成果物として正しいことを確かめる。
  const validate = new Ajv2020({ strict: false }).compile(committed);

  it("accepts a deck that validateDeck accepts", () => {
    const deck = fullDeck();
    expect(validateDeck(deck)).toEqual([]);
    expect(validate(deck), JSON.stringify(validate.errors)).toBe(true);
  });

  it.each([
    [
      "non-integer EMU",
      (d: Deck) => {
        (d.slides[0]!.elements[1] as { frame: { x: number } }).frame.x = 0.5;
      },
    ],
    [
      "lowercase rgb",
      (d: Deck) => {
        d.theme.colors.dk1 = "ffffff";
      },
    ],
    [
      "unknown element type",
      (d: Deck) => {
        (d.slides[0]!.elements[1] as { type: string }).type = "table";
      },
    ],
    [
      "empty group",
      (d: Deck) => {
        (d.slides[0]!.elements[3] as { children: unknown[] }).children = [];
      },
    ],
    [
      "invalid geometry tuple",
      (d: Deck) => {
        (d.slides[0]!.elements[2] as { customGeometry: { paths: { commands: string[][] }[] } }).customGeometry.paths[0]!.commands[1]!.pop();
      },
    ],
    [
      "newline in nested run",
      (d: Deck) => {
        const t = d.slides[0]!.elements[0] as { text: { paragraphs: { inlines: { text?: string }[] }[] } };
        t.text.paragraphs[0]!.inlines[0]!.text = "a\nb";
      },
    ],
  ])("rejects %s in both validators", (_, mutate) => {
    const deck = fullDeck();
    mutate(deck);
    expect(validate(deck)).toBe(false);
    expect(validateDeck(deck).map((d) => d.code)).toContain("schema");
  });
});

it("JSON Schemaの再生成は入力変更を反映し、以前の生成結果を変えない", () => {
  const input = Type.Object({ text: Type.String() });
  const first = jsonSchemaOf(input);
  input.properties.text = Type.String({ minLength: 3 });
  const second = jsonSchemaOf(input);
  const ajv = new Ajv2020({ strict: false });
  expect(ajv.validate(first, { text: "a" })).toBe(true);
  expect(ajv.validate(second, { text: "a" })).toBe(false);
  expect(ajv.validate(second, { text: "abc" })).toBe(true);
  expect(jsonSchemaOf(input)).toEqual(second);
});

it("基本文書とOffice描画ビューのスキーマを同じ検証器へ登録できる", { timeout: HEAVY_TEST_TIMEOUT }, async () => {
  const basic = (await import("@ptica/core")).deckJsonSchema();
  const validator = new Ajv2020({ strict: false }).addSchema(basic).addSchema(committed);
  expect(validator.validate(String(basic.$id), fullDeck())).toBe(false);
  expect(validator.validate(committed.$id, fullDeck())).toBe(true);
});
