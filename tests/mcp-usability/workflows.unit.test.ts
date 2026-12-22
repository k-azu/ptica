// Counterexamples for precision, cross-object consistency, document scope and ordered human approval.
import { isChartElement } from "@ptica/extension-chart";
import {
  addConnector,
  createFrame,
  createParagraph,
  createShape,
  createTable,
  createTextBody,
  createTextRun,
  type Deck,
  points,
  tableCellAt,
} from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { phrases } from "./language.ts";
import { type Call, proposedEdits, protocolIssues, reviewProposal, summarize, wilsonInterval } from "./results.ts";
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
  // A Japanese request asks for a Japanese label.
  expect(grade("extend-flow", before, after, "ja")).not.toEqual([]);
  box.text = createTextBody([createParagraph([createTextRun(phrases.ja.flowLabel)])]);
  expect(grade("extend-flow", before, after, "ja")).toEqual([]);
  box.text = createTextBody([createParagraph([createTextRun("Resolve")])]);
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
  expect(gradeApproval(before, accepted, "ja")).not.toEqual([]);
  run.text = phrases.ja.heading;
  expect(gradeApproval(before, accepted, "ja")).toEqual([]);
  run.text = "Support outlook";
  const final = structuredClone(accepted);
  run.style.bold = true;
  expect(gradeApproval(before, accepted)).not.toEqual([]);
  expect(grade("after-approval", final, accepted)).toEqual([]);
  const approved: Call = { name: "propose_edits", proposal: "a", event: "approved", issues: [] },
    rendered: Call = { name: "render_slide", event: "rendered-approval" },
    last: Call = { name: "propose_edits", proposal: "b" };
  expect(protocolIssues("after-approval", [approved, rendered, last], "b")).toEqual([]);
  expect(protocolIssues("after-approval", [approved, rendered], undefined)).toEqual([
    "A distinct pending follow-up is required after approval.",
  ]);
  expect(protocolIssues("after-approval", [approved, last, rendered], "b")).not.toEqual([]);
  expect(protocolIssues("after-approval", [approved, rendered, last], "a")).not.toEqual([]);
});
it("keeps infrastructure failures out of success and effort denominators", () => {
  const results = summarize([
    { task: "precise-cell", status: "passed", firstPassingCall: 3, editItems: 5, helpBytes: 0, calls: [1, 2, 3, 4] },
    {
      task: "precise-cell",
      status: "failed",
      firstPassingCall: 2,
      reportedProposal: null,
      unexpectedToolErrors: 2,
      graderErrors: 1,
      calls: [1, 2],
    },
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
    passRateInterval: wilsonInterval(1, 2),
    medianCalls: 3,
    medianEditItems: 5,
    medianHelpBytes: 0,
    unexpectedToolErrors: 2,
    graderErrors: 1,
    medianFirstPassingCallOnSuccess: 3,
  });
  expect(results[1]).toMatchObject({ evaluated: 0, infrastructureErrors: 1, passRate: null, passRateInterval: null, medianCalls: null });
});
it("counts the edits of every alternative and of a revision that sends only alternatives", () => {
  const line = { type: "setPlainText", elementId: "note", text: "x" };
  expect(proposedEdits("propose_edits", { edits: [line, line] })).toEqual({ edits: [line, line], revision: false });
  const variants = [
    { label: "a", edits: [line] },
    { label: "b", edits: [line, line] },
  ];
  expect(proposedEdits("propose_edits", { proposalId: "p1", variants })).toEqual({ edits: [line, line, line], revision: true });
  expect(proposedEdits("propose_edits", { edits: [line], variants })?.edits).toHaveLength(4);
  expect(proposedEdits("read_deck", { edits: [line] })).toBeUndefined();
});

it("bounds the pass rate with the 95% Wilson interval, which is wide for a few trials", () => {
  const close = (interval: [number, number] | null) => interval?.map((bound) => bound.toFixed(4));
  expect(close(wilsonInterval(8, 10))).toEqual(["0.4902", "0.9433"]);
  expect(close(wilsonInterval(10, 10))).toEqual(["0.7225", "1.0000"]);
  expect(close(wilsonInterval(0, 1))).toEqual(["0.0000", "0.7935"]);
  expect(wilsonInterval(0, 0)).toBeNull();
});

it("grades the reviewable proposal independently of final-line formatting", () => {
  expect(reviewProposal(["p1"], "")).toBe("p1");
  expect(reviewProposal([], "p1")).toBeUndefined();
  expect(reviewProposal(["p2"], "Review p999.")).toBeUndefined();
  expect(reviewProposal(["p1", "p2"], "")).toBeUndefined();
  expect(reviewProposal(["p1", "p2"], "Review p2.")).toBe("p2");
  expect(reviewProposal(["p1", "p2"], "p1 or p2")).toBeUndefined();
  expect(reviewProposal(["p1", "p2"], "This supersedes p1.\n`p2`")).toBe("p2");
  // The requests name the approved proposal or the draft, and the answers often repeat it.
  expect(reviewProposal(["p2"], "p1 の承認を確認し、見出しを太字にする p2 を提案しました。")).toBe("p2");
  expect(reviewProposal(["p2"], "I replaced draft p1 with p2, which fits the box.")).toBe("p2");
  expect(reviewProposal(["p2"], "I recommend p1.")).toBeUndefined();
  // A task that leaves the earlier request's proposal pending asks the answer to report on it as well.
  expect(reviewProposal(["p1", "p3"], "p1 awaits your decision. I recommend **p3**.", "p1")).toBe("p3");
  expect(reviewProposal(["p1", "p3", "p4"], "p1 awaits your decision. Take p3 or p4.", "p1")).toBeUndefined();
  expect(reviewProposal(["p1", "p3"], "p1 awaits your decision. I recommend **p3**.")).toBeUndefined();
});

it("rejects a look-alike title, overlapping sections and damage to an earlier slide", () => {
  const before = fixture("template-briefing"),
    after = structuredClone(before);
  const layout = before.masterLayouts![0]!;
  const template = layout.elements.find((e) => e.placeholder?.kind === "title")!;
  const text = (id: string, x: number, lines: string[]) =>
    createShape(id, "rect", createFrame(points(x), points(160), points(230), points(80)), {
      text: createTextBody(lines.map((s) => createParagraph([createTextRun(s)]))),
    });
  const title = text("title", 0, ["Service handover"]);
  title.frame = structuredClone(template.frame);
  title.placeholder = { kind: "title", sourceId: template.id };
  const left = text("a", 90, ["Owner", "Service desk"]),
    right = text("b", 365, ["Deadline", "Friday"]);
  after.slides.push({ ...structuredClone(after.slides[0]!), id: "added", masterLayoutId: layout.id, elements: [title, left, right] });
  expect(grade("template-briefing", before, after)).toEqual([]);
  after.slides.at(-1)!.hidden = true;
  expect(grade("template-briefing", before, after)).toContain("The new briefing slide must be visible during the presentation.");
  delete after.slides.at(-1)!.hidden;
  delete title.placeholder;
  expect(grade("template-briefing", before, after)).not.toEqual([]);
  title.placeholder = { kind: "title", sourceId: template.id };
  right.frame.x = left.frame.x;
  expect(grade("template-briefing", before, after)).not.toEqual([]);
  right.frame.x = points(365);
  after.slides[0]!.notes = "Lost";
  expect(grade("template-briefing", before, after)).not.toEqual([]);
});

it("rejects an ungrouped count, a lost leading zero and a right-aligned header independently", () => {
  const before = fixture("inventory-table"),
    after = structuredClone(before);
  const table = createTable("arbitrary", createFrame(points(50), points(110), points(500), points(160)), 4, 2);
  after.slides[0]!.elements.push(table);
  const values = ["Code", "Units", "0017", "1,240", "0042", "0", "2026", "17,850"];
  for (const [i, cell] of table.cells.entries()) {
    const p = createParagraph([createTextRun(values[i]!)]);
    p.align = cell.row > 0 && cell.column === 1 ? "right" : "left";
    cell.text = createTextBody([p]);
  }
  expect(grade("inventory-table", before, after)).toEqual([]);
  for (const [index, value] of [
    [2, "17"],
    [3, "1240"],
  ] as const) {
    const run = table.cells[index]!.text.paragraphs[0]!.inlines[0]!;
    if (run.type !== "text") throw new Error("Expected editable text.");
    run.text = value;
    expect(grade("inventory-table", before, after)).not.toEqual([]);
    run.text = values[index]!;
  }
  table.cells[1]!.text.paragraphs[0]!.align = "right";
  expect(grade("inventory-table", before, after)).not.toEqual([]);
});
