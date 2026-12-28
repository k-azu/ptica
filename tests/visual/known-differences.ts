import { masterGraphics } from "@ptica/core/engine";
import type { Deck, SlideElement } from "@ptica/extension-office/model";
import type { Limits, SlideReport } from "./compare.ts";
import type { MissingContent } from "./content.ts";
import type { RegionReport } from "./regions.ts";

export type DifferenceKind = "chart-text" | "drawing" | "line-breaks" | "offset" | "pixels" | "unverified";

/** A difference without an element belongs to the slide itself. */
export interface Difference {
  slideId: string;
  elementId?: string;
  kind: DifferenceKind;
  /** A distance in px for `offset`, a ratio for `pixels` and a count for the other kinds. */
  amount: number;
}

export interface KnownDifference {
  slideId: string;
  elementId?: string;
  kind: DifferenceKind;
  atMost: number;
  reason: string;
}

export interface RecordedDifference {
  observed: Difference;
  record: KnownDifference;
}

export interface Judgement {
  unexpected: Difference[];
  worse: RecordedDifference[];
  accepted: RecordedDifference[];
  resolved: KnownDifference[];
}

export function slideDifferences(slide: SlideReport, limits: Limits): Difference[] {
  const differences = new Map<string, Difference>();
  const add = (kind: DifferenceKind, amount: number, elementId?: string) => {
    const difference: Difference = { slideId: slide.slideId, ...(elementId === undefined ? {} : { elementId }), kind, amount };
    const same = differences.get(keyOf(difference));
    if (!same) differences.set(keyOf(difference), difference);
    else same.amount = kind === "offset" ? Math.max(same.amount, amount) : same.amount + amount;
  };
  for (const { elementId, missingFromWeb, missingFromReference } of slide.chartTexts) {
    const labels = missingFromWeb.length + missingFromReference.length;
    if (labels) add("chart-text", labels, elementId);
  }
  for (const area of slide.missingContent) add("drawing", area.pixels, smallestRegionAround(area, slide.regions)?.elementId);
  for (const box of slide.boxes) for (const { kind, amount } of box.issues) add(kind, amount, box.elementId);
  for (const { elementId, ratio, passed } of slide.regions) {
    if (passed) continue;
    if (ratio === null || !Number.isFinite(ratio)) add("unverified", 1, elementId);
    else add("pixels", ratio, elementId);
  }
  if (slide.issues.length) add("unverified", slide.issues.length);
  if (!Number.isFinite(slide.diffRatio)) add("unverified", 1);
  else if (slide.diffRatio > limits.pixelRatio) add("pixels", slide.diffRatio);
  return [...differences.values()];
}

function smallestRegionAround(area: MissingContent, regions: RegionReport[]): RegionReport | undefined {
  const x = area.x + area.width / 2;
  const y = area.y + area.height / 2;
  return regions
    .filter((r) => x >= r.x && x <= r.x + r.width && y >= r.y && y <= r.y + r.height)
    .toSorted((a, b) => a.width * a.height - b.width * b.height)[0];
}

type Place = Pick<Difference, "slideId" | "elementId" | "kind">;

const keyOf = ({ slideId, elementId, kind }: Place) => JSON.stringify([slideId, elementId ?? null, kind]);

export const placeOf = ({ slideId, elementId, kind }: Place) => `${slideId} ${elementId === undefined ? "" : `${elementId} `}${kind}`;

export function judgeDifferences(observed: Difference[], known: KnownDifference[]): Judgement {
  const unobserved = recordsByPlace(known);
  const judgement: Judgement = { unexpected: [], worse: [], accepted: [], resolved: [] };
  for (const difference of observed) {
    const key = keyOf(difference);
    const record = unobserved.get(key);
    unobserved.delete(key);
    if (!record) judgement.unexpected.push(difference);
    else judgement[difference.amount > record.atMost ? "worse" : "accepted"].push({ observed: difference, record });
  }
  judgement.resolved.push(...unobserved.values());
  return judgement;
}

function recordsByPlace(known: KnownDifference[]): Map<string, KnownDifference> {
  const records = new Map<string, KnownDifference>();
  for (const record of known) {
    const key = keyOf(record);
    if (records.has(key)) throw new Error(`Known difference "${placeOf(record)}" is a duplicate. Keep one record for each place and kind.`);
    if (!record.reason.trim()) throw new Error(`Known difference "${placeOf(record)}" has no reason. State why it is accepted for now.`);
    if (!Number.isFinite(record.atMost) || record.atMost <= 0)
      throw new Error(`Known difference "${placeOf(record)}" needs a finite atMost above 0, not ${record.atMost}.`);
    records.set(key, record);
  }
  return records;
}

export function checkKnownDifferences(deck: Deck, known: KnownDifference[]): void {
  recordsByPlace(known);
  for (const record of known) {
    const slide = deck.slides.find((s) => s.id === record.slideId);
    if (!slide) throw new Error(`Known difference "${placeOf(record)}" names a slide that is not in the deck.`);
    if (record.elementId !== undefined && !holds([...masterGraphics(deck, slide), ...slide.elements], record.elementId))
      throw new Error(`Known difference "${placeOf(record)}" names an element that is not on the slide.`);
  }
}

function holds(elements: SlideElement[], id: string): boolean {
  return elements.some(
    (el) =>
      el.id === id || (el.type === "group" && holds(el.children, id)) || (el.type === "table" && el.cells.some((cell) => cell.id === id)),
  );
}

const STEPS_PER_UNIT: Record<DifferenceKind, number> = {
  "chart-text": 1,
  drawing: 1,
  "line-breaks": 1,
  offset: 10,
  pixels: 10000,
  unverified: 1,
};

export function boundFor({ kind, amount }: Difference): number {
  return Math.ceil(amount * STEPS_PER_UNIT[kind]) / STEPS_PER_UNIT[kind];
}

/** The record for a deck module. Its empty reason is rejected, so that a person has to write one. */
export function knownDifferenceRecord(difference: Difference): string {
  const { slideId, elementId, kind } = difference;
  const element = elementId === undefined ? "" : ` elementId: ${JSON.stringify(elementId)},`;
  return `{ slideId: ${JSON.stringify(slideId)},${element} kind: "${kind}", atMost: ${boundFor(difference)}, reason: "" }`;
}
