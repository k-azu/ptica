// Counterexamples for precision, cross-object consistency, document scope and ordered human approval.
import { isChartElement } from "@ptica/extension-chart";
import {
  addConnector,
  createFrame,
  createParagraph,
  createShape,
  createTextBody,
  createTextRun,
  type Deck,
  points,
  tableCellAt,
} from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { type Call, protocolIssues, summarize } from "./results.ts";
import { fixture, grade } from "./tasks.ts";
import { documentsFor, gradeApproval } from "./workflows.ts";

function numberIn(deck: Deck, row: number, col: number) {
  const table = deck.slides[0]!.elements.find((el) => el.type === "table")!;
  const cell = tableCellAt(table, row, col)!;
  const run = cell.text.paragraphs[0]!.inlines[0]!;
  if (run.type !== "text") throw new Error("Missing numeric run.");
  return run;
}
it("rejects a global replacement and lost styling even when the requested cell is correct", () => {
  const before = fixture("precise-cell"),
    after = structuredClone(before);
  numberIn(after, 2, 2).text = "47";
  expect(grade("precise-cell", before, after)).toEqual([]);
  numberIn(after, 1, 1).text = "47";
  expect(grade("precise-cell", before, after)).not.toEqual([]);
  numberIn(after, 1, 1).text = "42";
  numberIn(after, 2, 2).style.bold = false;
  expect(grade("precise-cell", before, after)).not.toEqual([]);
});
it("requires the same correction in both places and preserves the other series", () => {
  const before = fixture("linked-data"),
    after = structuredClone(before);
  numberIn(after, 2, 1).text = "47";
  expect(grade("linked-data", before, after)).not.toEqual([]);
  const chart = after.slides[0]!.elements.find(isChartElement)!;
  chart.data.series[0]!.values[1] = 47;
  expect(grade("linked-data", before, after)).toEqual([]);
  chart.data.series[1]!.values[1] = 47;
  expect(grade("linked-data", before, after)).not.toEqual([]);
});
it("requires attached endpoints and an in-bounds box, independent of the assigned IDs", () => {
  const before = fixture("extend-flow"),
    after = structuredClone(before),
    slide = after.slides[0]!;
  const box = createShape("x", "rect", createFrame(points(375), points(160), points(116), points(48)), {
    text: createTextBody([createParagraph([createTextRun("Resolve")])]),
  });
  slide.elements.push(box);
  const [op] = addConnector(after, "y", "triage", "x");
  if (op?.type !== "insertElement" || op.element.type !== "shape") throw new Error("Expected a connector.");
  slide.elements.push(op.element);
  expect(grade("extend-flow", before, after)).toEqual([]);
  box.frame.x = after.slideSize.cx;
  expect(grade("extend-flow", before, after)).not.toEqual([]);
  box.frame.x = points(375);
  op.element.connections!.end!.elementId = "intake";
  expect(grade("extend-flow", before, after)).not.toEqual([]);
});
it("varies the target report and rejects even an earlier proposal against the distractor", () => {
  const deck = fixture("select-document");
  const first = documentsFor("select-document", deck, 1),
    second = documentsFor("select-document", deck, 2);
  expect(first.target).not.toEqual(second.target);
  expect(first.documents[1]!.deck).toBe(deck);
  expect(second.documents[0]!.deck).toBe(deck);
  expect(
    protocolIssues(
      "select-document",
      [
        { name: "propose_edits", proposal: "p1", event: "wrong-document" },
        { name: "propose_edits", proposal: "p2" },
      ],
      "p2",
    ),
  ).not.toEqual([]);
});
it("requires the approved rename, its render and a later pending proposal in that order", () => {
  const before = fixture("after-approval"),
    accepted = structuredClone(before);
  expect(gradeApproval(before, accepted)).not.toEqual([]);
  const title = accepted.slides[0]!.elements[0]!;
  if (title.type !== "shape") throw new Error("Expected a heading.");
  const run = title.text!.paragraphs[0]!.inlines[0]!;
  if (run.type !== "text") throw new Error("Expected a title.");
  run.text = "Support outlook";
  expect(gradeApproval(before, accepted)).toEqual([]);
  const final = structuredClone(accepted);
  run.style.bold = true;
  expect(gradeApproval(before, accepted)).not.toEqual([]);
  expect(grade("after-approval", final, accepted)).toEqual([]);
  const approved: Call = { name: "propose_edits", proposal: "a", event: "approved", issues: [] },
    rendered: Call = { name: "render_slide", event: "rendered-approval" },
    last: Call = { name: "propose_edits", proposal: "b" };
  expect(protocolIssues("after-approval", [approved, rendered, last], "b")).toEqual([]);
  expect(protocolIssues("after-approval", [approved, last, rendered], "b")).not.toEqual([]);
  expect(protocolIssues("after-approval", [approved, rendered, last], "a")).not.toEqual([]);
});
it("keeps infrastructure failures out of success and effort denominators", () => {
  const results = summarize([
    { task: "precise-cell", status: "passed", firstPassingCall: 3, calls: [1, 2, 3, 4] },
    { task: "precise-cell", status: "failed", firstPassingCall: 2, reportedProposal: null, unexpectedToolErrors: 2, calls: [1, 2] },
    { task: "precise-cell", status: "infrastructure-error", calls: [] },
    { task: "select-document", status: "infrastructure-error", calls: [] },
  ]);
  expect(results[0]).toMatchObject({
    attempts: 3,
    withPassingProposal: 2,
    passingProposalWithoutReportedId: 1,
    evaluated: 2,
    passed: 1,
    failed: 1,
    passRate: 0.5,
    medianCalls: 3,
    unexpectedToolErrors: 2,
    medianFirstPassingCallOnSuccess: 3,
  });
  expect(results[1]).toMatchObject({ evaluated: 0, infrastructureErrors: 1, passRate: null, medianCalls: null });
});
