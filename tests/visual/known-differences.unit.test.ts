import { resolve } from "node:path";
import { pathToFileURL } from "node:url";
import { createChart } from "@ptica/extension-chart";
import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
} from "@ptica/extension-office/model";
import { describe, expect, it } from "vitest";
import type { TextAnchor } from "./anchors.ts";
import { assessSlide, compareBoxes, DEFAULT_LIMITS, type PdfTextItem, type SlideMeasurements, type SlideReport } from "./compare.ts";
import {
  checkKnownDifferences,
  type Difference,
  judgeDifferences,
  type KnownDifference,
  knownDifferenceRecord,
  slideDifferences,
} from "./known-differences.ts";
import { desktopDecks } from "./powerpoint-check.ts";
import type { RegionReport } from "./regions.ts";

const matching = { boxes: [], issues: [], diffRatio: 0, regions: [], missingContent: [], chartTexts: [] };

function slideReport(measurements: Partial<SlideMeasurements & Pick<SlideReport, "boxes">>): SlideReport {
  const measured = { ...matching, ...measurements };
  const checks = assessSlide(measured, DEFAULT_LIMITS);
  return { index: 1, slideId: "s", rawRatio: 0, ...measured, checks, passed: checks.passed };
}

const line = (text: string, y = 30, x = 10, width = 50): PdfTextItem => ({ text, x, y, width, height: 20 });

function textSlide(
  text: string,
  ours: PdfTextItem[],
  reference: PdfTextItem[],
  { layout = [{ elementId: "box", paragraphs: [], overflow: false }], anchors = [] as TextAnchor[], rot = 0 } = {},
) {
  const deck = createEmptyDeck();
  const box = createTextBox("box", createFrame(0, 0, 952500, 952500), createTextBody([createParagraph([createTextRun(text)])]));
  box.frame.rot = rot;
  deck.slides.push(createSlide("s", [box]));
  return slideReport(compareBoxes(deck, 0, layout, ours, reference, 1280, DEFAULT_LIMITS, anchors));
}

const region = (elementId: string, size: number, ratio = 0): RegionReport => ({
  elementId,
  x: 0,
  y: 0,
  width: size,
  height: size,
  ratio,
  rawRatio: ratio,
  passed: ratio <= DEFAULT_LIMITS.regionPixelRatio,
  issue: null,
});
const missing = (x: number, y: number, pixels: number) => ({ missingFrom: "web" as const, x, y, width: 10, height: 10, pixels });

describe("the differences of a slide", () => {
  const box = (kind: Difference["kind"], amount: number) => ({ slideId: "s", elementId: "box", kind, amount });
  const cases: [string, SlideReport, Difference[]][] = [
    ["nothing", slideReport({}), []],
    ["the same text", textSlide("ABC", [line("ABC")], [line("ABC")]), []],
    ["a line within the limits", textSlide("ABC", [line("ABC", 30.9)], [line("ABC")]), []],
    [
      "the labels that either side of a chart lacks",
      slideReport({
        chartTexts: [
          { elementId: "chart", missingFromWeb: ["3"], missingFromReference: ["2", "4"] },
          { elementId: "other", missingFromWeb: [], missingFromReference: [] },
        ],
      }),
      [{ slideId: "s", elementId: "chart", kind: "chart-text", amount: 3 }],
    ],
    [
      "drawings, in the smallest region around their center or else on the slide",
      slideReport({
        regions: [region("large", 300), region("small", 100)],
        missingContent: [missing(10, 10, 8), missing(94, 20, 9), missing(200, 200, 20), missing(500, 500, 30), missing(600, 500, 1)],
      }),
      [
        { slideId: "s", elementId: "small", kind: "drawing", amount: 17 },
        { slideId: "s", elementId: "large", kind: "drawing", amount: 20 },
        { slideId: "s", kind: "drawing", amount: 31 },
      ],
    ],
    [
      "the lines of either side that break elsewhere",
      textSlide("ABCDEFGHI", [line("ABC"), line("DEF", 60), line("GHI", 90)], [line("ABC"), line("DEFGHI", 60)]),
      [box("line-breaks", 3)],
    ],
    [
      "the same lines in another order",
      textSlide("ABCDEF", [line("ABC"), line("DEF", 60)], [line("DEF"), line("ABC", 60)]),
      [box("line-breaks", 1)],
    ],
    ["a moved line", textSlide("ABC", [line("ABC", 33)], [line("ABC")]), [box("offset", 3)]],
    [
      "the largest of the distances in a box",
      textSlide("ABCDEF", [line("ABC", 30, 12, 54), line("DEF", 65)], [line("ABC"), line("DEF", 60)], {
        anchors: [{ slideId: "s", elementId: "box", text: "ABC", edge: "end" }],
      }),
      [box("offset", 6)],
    ],
    [
      "an anchor that cannot be measured",
      textSlide("ABC", [line("ABC")], [line("ABC")], { anchors: [{ slideId: "s", elementId: "box", text: "B", edge: "end" }] }),
      [box("unverified", 1)],
    ],
    [
      "the pixels of a region and of the slide",
      slideReport({ diffRatio: 0.02, regions: [region("shape", 100, 0.3), region("same", 100, 0.001)] }),
      [
        { slideId: "s", elementId: "shape", kind: "pixels", amount: 0.3 },
        { slideId: "s", kind: "pixels", amount: 0.02 },
      ],
    ],
    [
      "a region outside the picture",
      slideReport({ regions: [{ ...region("outside", 100), ratio: null, rawRatio: null, passed: false, issue: "outside" }] }),
      [{ slideId: "s", elementId: "outside", kind: "unverified", amount: 1 }],
    ],
    ["pixels that were not measured", slideReport({ diffRatio: Number.NaN }), [{ slideId: "s", kind: "unverified", amount: 1 }]],
    ["issues of the slide", slideReport({ issues: ["first", "second"] }), [{ slideId: "s", kind: "unverified", amount: 2 }]],
    [
      "overflow",
      textSlide("ABC", [line("ABC")], [line("ABC")], { layout: [{ elementId: "box", paragraphs: [], overflow: true }] }),
      [box("unverified", 1)],
    ],
    ["a text box that is not in the DOM", textSlide("ABC", [line("ABC")], [line("ABC")], { layout: [] }), [box("unverified", 1)]],
    ["text that differs from the document", textSlide("ABCDEF", [line("ABC")], [line("ABC")]), [box("unverified", 1)]],
  ];

  it.each(cases)("reports %s", (_name, slide, differences) => {
    expect(slideDifferences(slide, DEFAULT_LIMITS)).toEqual(differences);
    expect(slide.passed).toBe(differences.length === 0);
  });

  it.each([
    ["text on one side only", textSlide("ABC", [line("ABC")], [])],
    ["a rotated text box", textSlide("ABC", [line("ABC")], [line("ABC")], { rot: 60000 })],
    ["invalid coordinates", textSlide("ABC", [line("ABC", Number.NaN)], [line("ABC")])],
  ])("reports %s as unverified", (_name, slide) => {
    expect(slide.passed).toBe(false);
    expect(slideDifferences(slide, DEFAULT_LIMITS)).toContainEqual(expect.objectContaining({ kind: "unverified" }));
  });
});

describe("the judgement of known differences", () => {
  const moved: Difference = { slideId: "s", elementId: "box", kind: "offset", amount: 2 };
  const record: KnownDifference = {
    slideId: "s",
    elementId: "box",
    kind: "offset",
    atMost: 2,
    reason: "PowerPoint rounds the line height.",
  };
  const none = { unexpected: [], worse: [], accepted: [], resolved: [] };

  it("reports a difference without a record as unexpected", () => {
    expect(judgeDifferences([moved], [])).toEqual({ ...none, unexpected: [moved] });
  });
  it("accepts a difference up to its bound and reports a larger one as worse", () => {
    expect(judgeDifferences([moved], [record])).toEqual({ ...none, accepted: [{ observed: moved, record }] });
    const larger = { ...moved, amount: 2.01 };
    expect(judgeDifferences([larger], [record])).toEqual({ ...none, worse: [{ observed: larger, record }] });
  });
  it.each<[string, Partial<Difference>]>([
    ["slide", { slideId: "t" }],
    ["element", { elementId: "other" }],
    ["kind", { kind: "pixels" }],
  ])("does not extend a record to another %s", (_name, change) => {
    const second = { ...moved, ...change };
    expect(judgeDifferences([moved, second], [record])).toEqual({ ...none, unexpected: [second], accepted: [{ observed: moved, record }] });
  });
  it("keeps the slide itself apart from its elements", () => {
    const slide: Difference = { slideId: "s", kind: "offset", amount: 1 };
    expect(judgeDifferences([slide], [record])).toEqual({ ...none, unexpected: [slide], resolved: [record] });
  });
  it("reports a record without a difference as resolved", () => {
    expect(judgeDifferences([], [record])).toEqual({ ...none, resolved: [record] });
  });
  it.each<[string, KnownDifference[], string]>([
    ["a duplicate", [record, { ...record, atMost: 5 }], "duplicate"],
    ["an empty reason", [{ ...record, reason: " " }], "reason"],
    ["a bound of zero", [{ ...record, atMost: 0 }], "atMost"],
    ["a negative bound", [{ ...record, atMost: -1 }], "atMost"],
    ["an infinite bound", [{ ...record, atMost: Number.POSITIVE_INFINITY }], "atMost"],
    ["a bound that is not a number", [{ ...record, atMost: Number.NaN }], "atMost"],
  ])("rejects %s", (_name, records, message) => {
    expect(() => judgeDifferences([moved], records)).toThrow(message);
  });

  it.each<[Difference, string]>([
    [{ ...moved, amount: 2.31 }, '{ slideId: "s", elementId: "box", kind: "offset", atMost: 2.4, reason: "" }'],
    [{ slideId: "s", kind: "pixels", amount: 0.01234 }, '{ slideId: "s", kind: "pixels", atMost: 0.0124, reason: "" }'],
    [{ slideId: "s", kind: "drawing", amount: 17 }, '{ slideId: "s", kind: "drawing", atMost: 17, reason: "" }'],
  ])("writes a record that lacks only the reason", (difference, text) => {
    expect(knownDifferenceRecord(difference)).toBe(text);
  });
});

describe("the records of a deck", () => {
  const deck = createEmptyDeck();
  const table = createTable("table", createFrame(0, 0, 1905000, 952500), 1, 2);
  const frame = createFrame(0, 0, 952500, 952500);
  const chart = createChart("chart", frame, { kind: "bar", title: "", categories: ["A"], series: [] });
  deck.slides.push(createSlide("s", [createGroup("group", [createShape("child", "rect", frame)]), table, chart]), createSlide("t", []));
  deck.masters = [{ id: "master", name: "Master", background: { kind: "none" }, elements: [createShape("logo", "rect", frame)] }];
  deck.masterLayouts = [
    { id: "layout", masterId: "master", name: "Layout", background: { kind: "none" }, elements: [createShape("band", "rect", frame)] },
  ];
  deck.slides[0]!.masterLayoutId = "layout";
  const record = (slideId: string, elementId?: string): KnownDifference => ({
    slideId,
    ...(elementId === undefined ? {} : { elementId }),
    kind: "pixels",
    atMost: 0.1,
    reason: "Known.",
  });

  it.each([undefined, "group", "child", "table", table.cells[1]!.id, "chart", "band", "logo"])("finds %s", (elementId) => {
    expect(() => checkKnownDifferences(deck, [record("s", elementId)])).not.toThrow();
  });
  it("rejects a slide or an element that is not in the deck", () => {
    expect(() => checkKnownDifferences(deck, [record("absent")])).toThrow("absent");
    expect(() => checkKnownDifferences(deck, [record("s", "absent")])).toThrow("absent");
    expect(() => checkKnownDifferences(deck, [record("t", "child")])).toThrow("child");
  });
  it("rejects a record without a reason before anything is compared", () => {
    expect(() => checkKnownDifferences(deck, [{ ...record("s"), reason: "" }])).toThrow("reason");
  });
});

it.each(Object.entries(desktopDecks))("the records of the %s deck name places in the deck and give a reason", async (_name, path) => {
  const { deck, knownDifferences = [] } = await import(pathToFileURL(resolve(path)).href);
  checkKnownDifferences(deck, knownDifferences);
});
