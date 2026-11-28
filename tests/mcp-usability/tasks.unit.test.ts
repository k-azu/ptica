import { chartFromTsv, createChart } from "@ptica/extension-chart";
import { createFrame, points } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { fixture, grade, humanNote, reportedProposal, requestedNote } from "./tasks.ts";

it("checks native chart data, placement and unrelated content independently", () => {
  const before = fixture(),
    after = structuredClone(before);
  const chart = createChart(
    "volume",
    createFrame(points(48), points(96), points(460), points(210)),
    chartFromTsv("Month\tCount\nJanuary\t120\nFebruary\t135\nMarch\t160\nApril\t150", "bar", "Monthly inquiries"),
  );
  after.slides[0]!.elements.push(chart);
  expect(grade("native-chart", before, before)).not.toEqual([]);
  expect(grade("native-chart", before, after)).toEqual([]);
  chart.data.series[0]!.values[1] = 999;
  expect(grade("native-chart", before, after)).not.toEqual([]);
  chart.data.series[0]!.values[1] = 135;
  chart.frame.y = 0;
  expect(grade("native-chart", before, after)).not.toEqual([]);
  chart.frame.y = points(96);
  after.slides[1]!.notes = "Unrequested change";
  expect(grade("native-chart", before, after)).not.toEqual([]);
});
it("requires the newer human notes and preserves everything outside the requested edit", () => {
  const before = fixture();
  before.slides[0]!.notes += ` ${humanNote}`;
  const after = structuredClone(before);
  after.slides[0]!.notes += `\n${requestedNote}`;
  expect(grade("concurrent-notes", before, after)).toEqual([]);
  expect(grade("concurrent-notes", fixture(), after)).not.toEqual([]);
  const reformatted = structuredClone(after);
  reformatted.slides[0]!.notes = reformatted.slides[0]!.notes!.replace("Draft for", "Draft  for");
  expect(grade("concurrent-notes", before, reformatted)).not.toEqual([]);
  after.slides[1]!.notes = "Extra note";
  expect(grade("concurrent-notes", before, after)).not.toEqual([]);
  const stale = fixture();
  stale.slides[0]!.notes += ` ${requestedNote}`;
  expect(grade("concurrent-notes", before, stale)).not.toEqual([]);
});

it("grades the final recommendation and rejects an ambiguous or missing ID", () => {
  expect(reportedProposal("I replaced p1.\n\n`p2`", ["p1", "p2"])).toBe("p2");
  expect(reportedProposal("p1 or p2", ["p1", "p2"])).toBeUndefined();
  expect(reportedProposal("p1 failed", ["p1"])).toBeUndefined();
  expect(reportedProposal("**proposal-A**", ["proposal-A"])).toBe("proposal-A");
  expect(reportedProposal("p2", ["p1"])).toBeUndefined();
});
