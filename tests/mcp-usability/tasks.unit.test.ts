import { chartFromTsv, createChart } from "@ptica/extension-chart";
import { createFrame, createParagraph, createTextBody, createTextBox, createTextRun, points } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { phrases } from "./language.ts";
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

it("requires both facts, the original frame and text style, and the intact surrounding draft", () => {
  const before = fixture("repair-overflow");
  const box = createTextBox(
    "summary",
    createFrame(points(60), points(120), points(280), points(54)),
    createTextBody([createParagraph([createTextRun("There were 42 tickets across 5 teams during the reporting period.")])]),
  );
  before.slides[0]!.elements.push(box);
  const after = structuredClone(before),
    summary = after.slides[0]!.elements.at(-1)!;
  if (summary.type !== "shape") throw new Error("Expected summary shape.");
  const run = summary.text!.paragraphs[0]!.inlines[0]!;
  if (run.type !== "text") throw new Error("Expected summary run.");
  const issues = () => grade("repair-overflow", before, after);
  run.text = "5 teams handled 42 tickets.";
  expect(issues()).toEqual([]);
  run.text = "5 teams handled 142 tickets.";
  expect(issues()).not.toEqual([]);
  run.text = "42 tickets across 5 teams.";
  summary.frame.cy++;
  expect(issues()).not.toEqual([]);
  summary.frame.cy--;
  run.style.bold = !run.style.bold;
  expect(issues()).not.toEqual([]);
  run.style.bold = !run.style.bold;
  after.slides[1]!.notes = "Extra edit";
  expect(issues()).not.toEqual([]);
});

it("grades the final recommendation and rejects an ambiguous or missing ID", () => {
  expect(reportedProposal("I replaced p1.\n\n`p2`", ["p1", "p2"])).toBe("p2");
  expect(reportedProposal("p1 or p2", ["p1", "p2"])).toBeUndefined();
  expect(reportedProposal("p1 failed", ["p1"])).toBeUndefined();
  expect(reportedProposal("**proposal-A**", ["proposal-A"])).toBe("proposal-A");
  expect(reportedProposal("p2", ["p1"])).toBeUndefined();
});

it("expects the text that a Japanese request asks for, and not the English text", () => {
  const before = fixture(),
    after = structuredClone(before);
  const chart = createChart(
    "volume",
    createFrame(points(48), points(96), points(460), points(210)),
    chartFromTsv("月\t件数\n1月\t120\n2月\t135\n3月\t160\n4月\t150", "bar", phrases.ja.chartTitle),
  );
  after.slides[0]!.elements.push(chart);
  expect(grade("native-chart", before, after, "ja")).toEqual([]);
  expect(grade("native-chart", before, after, "en")).not.toEqual([]);
  // The Japanese sentence may follow the English notes directly.
  const notes = fixture();
  notes.slides[0]!.notes += ` ${humanNote}`;
  const appended = structuredClone(notes);
  appended.slides[0]!.notes += phrases.ja.note;
  expect(grade("concurrent-notes", notes, appended, "ja")).toEqual([]);
  appended.slides[0]!.notes = `${notes.slides[0]!.notes} ${requestedNote}`;
  expect(grade("concurrent-notes", notes, appended, "ja")).not.toEqual([]);
});
