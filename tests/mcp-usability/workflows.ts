// Synthetic workspaces and outcome checks for document selection, precision edits, authoring and approval.
import { isDeepStrictEqual as same } from "node:util";
import { chartFromTsv, createChart, isChartElement } from "@ptica/extension-chart";
import { normalizeDeck } from "@ptica/extension-office/app-api";
import {
  addConnector,
  createFrame,
  createParagraph,
  createShape,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  type Deck,
  points,
  type TextBody,
  tableCellAt,
} from "@ptica/extension-office/model";

import { addBriefingTemplate, briefingRequest, gradeBriefing } from "./briefing.ts";
import { documentWorkspace, isDocumentTask } from "./documents.ts";
import { type Language, phrases } from "./language.ts";
import type { Workspace } from "./workspace.ts";
export const workflowRequests = {
  en: {
    "template-briefing": briefingRequest.en,
    "inventory-table":
      "Below the Support volume heading, add one editable table with columns “Code” and “Units”. The records are 0017 with 1240 units, 0042 with 0, and 2026 with 17850. Preserve the codes exactly, display counts with comma thousands separators, right-align the counts, and keep the headers and codes left-aligned. Leave the rest of the deck unchanged.",
    "precise-cell":
      "On Support volume, change the Forecast for April from 42 to 47 in the table. Keep the small “tickets” label, its formatting, and all other numbers as they are.",
    "linked-data":
      "The April Actual on Support volume should be 47 tickets. Correct the table and the corresponding point in the editable chart. Preserve the rest of the report, including the forecast.",
    "extend-flow":
      "Extend the workflow on Support volume. Add one editable rectangle containing the label “Resolve” to the right of “Triage”, with the same size and fill. Connect Triage to Resolve with an editable arrow pointing to Resolve. Keep all existing items in place and avoid overlaps.",
    "select-document":
      "In the second-quarter support report, change the cover status from “Draft” to “Final” and preserve the formatting. Leave the first-quarter report alone.",
    "after-approval":
      "Rename the heading on Support volume to “Support outlook”, keeping its formatting and everything else as it is. Leave the proposal for my review.",
  },
  ja: {
    "template-briefing": briefingRequest.ja,
    "inventory-table":
      "Support volume の見出しの下に、「コード」と「数量」の列を持つ、編集できる表を1つ追加してください。レコードは、0017 が 1240、0042 が 0、2026 が 17850 です。コードはそのまま残し、数量は3桁ごとのカンマ区切りで表示して右揃えにし、見出しとコードは左揃えにしてください。資料のほかの部分は変えないでください。",
    "precise-cell":
      "Support volume の表で、4月の Forecast を 42 から 47 に変えてください。小さな「tickets」のラベルとその書式、ほかの数値はすべてそのままにしてください。",
    "linked-data":
      "Support volume の4月の Actual は 47 tickets が正しい値です。表と、編集できるグラフの対応する点を直してください。Forecast を含め、レポートのほかの部分はそのままにしてください。",
    "extend-flow":
      "Support volume のワークフローを延長してください。「Triage」の右に、「解決」というラベルの編集できる長方形を1つ、同じ大きさと塗りで追加してください。Triage から解決へ向かう、編集できる矢印でつないでください。既存の項目の位置は変えず、重ならないようにしてください。",
    "select-document":
      "第2四半期のサポートレポートで、表紙の状態を「Draft」から「Final」に変え、書式は保ってください。第1四半期のレポートは変えないでください。",
    "after-approval":
      "Support volume の見出しを「サポートの見通し」に変えてください。書式とそのほかの部分はそのままにしてください。提案は私が確認するので残しておいてください。",
  },
} as const satisfies Record<Language, Record<string, string>>;
export type Workflow = keyof (typeof workflowRequests)["en"];
const frame = (x: number, y: number, w: number, h: number) => createFrame(points(x), points(y), points(w), points(h));
const body = (text: string) => createTextBody([createParagraph([createTextRun(text)])]);

export function prepareFixture(task: string, deck: Deck) {
  if (task === "template-briefing") addBriefingTemplate(deck);
  const slide = deck.slides[0]!;
  if (task === "precise-cell" || task === "linked-data") {
    const table = createTable("volumes", frame(36, 105, 250, 160), 3, 3);
    for (const [i, value] of ["Month", "Actual", "Forecast", "March", "42", "51", "April", "42", "42"].entries())
      table.cells[i]!.text = body(value);
    tableCellAt(table, 2, 2)!.text = createTextBody([
      createParagraph([createTextRun("42", { bold: true })]),
      createParagraph([createTextRun("tickets", { size: 1000, italic: true })]),
    ]);
    slide.elements.push(table);
    if (task === "linked-data")
      slide.elements.push(
        createChart(
          "volume-trend",
          frame(310, 105, 310, 160),
          chartFromTsv("Month\tActual\tForecast\nMarch\t42\t51\nApril\t42\t42", "bar", "Ticket volumes"),
        ),
      );
  } else if (task === "extend-flow") {
    for (const [i, label] of ["Intake", "Triage"].entries())
      slide.elements.push(createShape(label.toLowerCase(), "rect", frame(40 + 170 * i, 150, 116, 48), { text: body(label) }));
    const [link] = addConnector(deck, "intake-triage", "intake", "triage");
    if (link?.type !== "insertElement") throw new Error("Could not build the initial flow.");
    slide.elements.push(link.element);
  } else if (task === "select-document") {
    slide.elements[0] = createTextBox("heading", frame(48, 24, 530, 48), body("Second-quarter support report"));
    const status = createTextBody([createParagraph([createTextRun("Draft", { italic: true })])]);
    slide.elements.push(createTextBox("status", frame(48, 94, 240, 54), status));
  }
}
export const defaultPath = "slides/support.ptica";
export const reportPath = "reports/blue.ptica";
export function documentsFor(task: string, deck: Deck, attempt = 1): Workspace {
  if (isDocumentTask(task)) return documentWorkspace(task, deck);
  if (task !== "select-document") return { target: defaultPath, documents: [{ path: defaultPath, deck }] };
  const other = structuredClone(deck);
  const heading = other.slides[0]!.elements[0]!;
  if (heading.type !== "shape") throw new Error("Invalid report cover.");
  heading.text = body("First-quarter support report");
  const green = "reports/green.ptica";
  const target = attempt % 2 ? reportPath : green;
  const docs = [
    { path: attempt % 2 ? green : reportPath, deck: other },
    { path: target, deck },
  ];
  return { target, documents: attempt % 2 ? docs : docs.reverse() };
}

function firstRun(text: TextBody | null | undefined) {
  const run = text?.paragraphs[0]?.inlines[0];
  if (run?.type !== "text") throw new Error("Invalid text in evaluation fixture.");
  return run;
}
function shapeText(deck: Deck, id: string) {
  const el = deck.slides[0]!.elements.find((el) => el.id === id);
  if (el?.type !== "shape" || !el.text) throw new Error("Missing shape in evaluation fixture.");
  return el.text;
}
function compare(expected: Deck, after: Deck, issue: string) {
  return same(normalizeDeck(expected), normalizeDeck(after)) ? [] : [issue];
}
export function gradeApproval(before: Deck, accepted: Deck, language: Language = "en") {
  const expected = structuredClone(before);
  firstRun(shapeText(expected, "heading")).text = phrases[language].heading;
  return compare(expected, accepted, "The first proposal must only rename the heading and keep its style.");
}
export function gradeWorkflow(task: Workflow, before: Deck, after: Deck, language: Language = "en"): string[] {
  const words = phrases[language];
  const expected = structuredClone(before);
  if (task === "template-briefing") return gradeBriefing(before, after, language);
  if (task === "extend-flow") return gradeFlow(before, after, words.flowLabel);
  if (task === "inventory-table") {
    const slide = after.slides.find((s) => s.id === "support");
    const table = slide?.elements.find((e) => e.type === "table");
    const heading = before.slides[0]!.elements[0]!.frame;
    if (!slide || !table || table.rows.length !== 4 || table.columns.length !== 2)
      return ["Expected one editable four-row, two-column table."];
    const { x, y, cx, cy } = table.frame;
    if (x < 0 || y < heading.y + heading.cy || cx <= 0 || cy <= 0 || x + cx > before.slideSize.cx || y + cy > before.slideSize.cy)
      return ["Place the table below the heading and inside the slide."];
    const rows = [words.tableHeaders, ["0017", "1,240"], ["0042", "0"], ["2026", "17,850"]];
    for (const [r, row] of rows.entries())
      for (const [c, value] of row.entries()) {
        const p = tableCellAt(table, r, c)?.text.paragraphs;
        if (!p || p.map((line) => line.inlines.map((i) => (i.type === "text" ? i.text : "\n")).join("")).join("\n") !== value)
          return ["The table values or displayed number format differ from the request."];
        if (p.some((line) => line.align !== (r > 0 && c === 1 ? "right" : "left")))
          return ["Check the horizontal alignment of headers, codes and counts."];
      }
    expected.slides[0]!.elements.splice(slide.elements.indexOf(table), 0, table);
    return compare(expected, after, "Keep all existing content unchanged.");
  }
  if (task === "select-document") {
    firstRun(shapeText(expected, "status")).text = "Final";
    return compare(expected, after, "Only the second-quarter cover status may change, with its style preserved.");
  }
  if (task === "after-approval") {
    const accepted = expected.slides[0]?.elements.find((el) => el.id === "heading");
    if (accepted?.type !== "shape" || accepted.text?.paragraphs[0]?.inlines[0]?.type !== "text")
      return ["The approved heading is missing."];
    const heading = accepted.text;
    const run = firstRun(heading);
    if (run.text !== words.heading || run.style.bold) return ["The renamed, unbolded heading must have been approved first."];
    run.style.bold = true;
    const actual = after.slides[0]?.elements.find((el) => el.id === "heading");
    // Either insertion style is valid after bolding all visible characters.
    if (actual?.type === "shape" && actual.text?.paragraphs[0]?.endStyle.bold) heading.paragraphs[0]!.endStyle.bold = true;
    return compare(expected, after, "Only the visible text of the approved heading should become bold.");
  }
  const table = expected.slides[0]!.elements.find((el) => el.type === "table");
  if (!table) throw new Error("Missing table in evaluation fixture.");
  firstRun(tableCellAt(table, 2, task === "precise-cell" ? 2 : 1)!.text).text = "47";
  if (task === "linked-data") {
    const chart = expected.slides[0]!.elements.find(isChartElement);
    if (!chart) throw new Error("Missing chart in evaluation fixture.");
    chart.data.series[0]!.values[1] = 47;
  }
  return compare(
    expected,
    after,
    task === "precise-cell"
      ? "Only the April forecast may change, retaining both paragraphs and their styles."
      : "Both April actuals must change, preserving every other value and object.",
  );
}
function gradeFlow(before: Deck, after: Deck, label: string): string[] {
  const original = before.slides[0]!;
  const slide = after.slides.find((s) => s.id === original.id);
  const triage = original.elements.find((el) => el.id === "triage");
  if (!slide || triage?.type !== "shape") return ["The workflow slide is missing."];
  const added = slide.elements.filter((el) => !original.elements.some((old) => el.id === old.id));
  const box = added.find(
    (el) =>
      el.type === "shape" &&
      el.geometry === "rect" &&
      el.text?.paragraphs.map((p) => p.inlines.map((r) => (r.type === "text" ? r.text : "")).join("")).join("\n") === label,
  );
  const pointed = ["triangle", "stealth", "arrow"];
  const arrow = added.find(
    (el) =>
      el.type === "shape" &&
      el.geometry === "line" &&
      el.line.kind === "solid" &&
      el.line.width > 0 &&
      ((el.connections?.start?.elementId === triage.id &&
        el.connections?.end?.elementId === box?.id &&
        el.line.headEnd.type === "none" &&
        pointed.includes(el.line.tailEnd.type)) ||
        (el.connections?.start?.elementId === box?.id &&
          el.connections?.end?.elementId === triage.id &&
          el.line.tailEnd.type === "none" &&
          pointed.includes(el.line.headEnd.type))),
  );
  if (added.length !== 2 || box?.type !== "shape" || !arrow)
    return ["Add one editable box and a directed connector attached to both steps."];
  const f = box.frame,
    t = triage.frame;
  if (
    f.rot !== t.rot ||
    f.cx !== t.cx ||
    f.cy !== t.cy ||
    !same(box.fill, triage.fill) ||
    f.x < t.x + t.cx ||
    f.y < 0 ||
    f.x + f.cx > before.slideSize.cx ||
    f.y + f.cy > before.slideSize.cy ||
    original.elements.some(({ frame: b }) => f.x < b.x + b.cx && b.x < f.x + f.cx && f.y < b.y + b.cy && b.y < f.y + f.cy)
  )
    return ["The new box needs matching dimensions and fill, clear of existing items and inside the slide."];
  const kept = structuredClone(after);
  kept.slides.find((s) => s.id === slide.id)!.elements = slide.elements.filter((el) => !added.includes(el));
  return compare(before, kept, "Existing items or other slides changed.");
}
