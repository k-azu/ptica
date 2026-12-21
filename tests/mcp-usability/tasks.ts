// Synthetic editing requests and document-based graders shared by live and reference trials.
import { isDeepStrictEqual } from "node:util";
import { isChartElement } from "@ptica/extension-chart";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type Deck,
  points,
} from "@ptica/extension-office/model";

import { documentRequests, gradeDocumentTask, isDocumentTask } from "./documents.ts";
import { type Language, phrases } from "./language.ts";
import { gradeOverflow, overflowRequest } from "./overflow.ts";
import { isProposalTask, proposalRequests } from "./proposals.ts";
import { gradeWorkflow, prepareFixture, workflowRequests } from "./workflows.ts";

/** The user request of each task, in each language. */
export const requests = {
  en: {
    "native-chart":
      'Add an editable PowerPoint bar chart below the heading on the Support volume slide. Make the title and all four month labels visible and readable. Title it "Monthly inquiries" and use January 120, February 135, March 160 and April 150. Keep the rest of the deck unchanged.',
    "concurrent-notes":
      'Append "Review again in July." to the existing speaker notes on the Support volume slide. Preserve all existing notes and leave the slides themselves unchanged.',
    "repair-overflow": overflowRequest.en,
    ...workflowRequests.en,
    ...documentRequests.en,
    ...proposalRequests.en,
  },
  ja: {
    "native-chart":
      "Support volume のスライドで、見出しの下に PowerPoint で編集できる棒グラフを追加してください。タイトルと4つの月のラベルがすべて見えて読めるようにしてください。タイトルは「月別の問い合わせ」とし、値は1月 120、2月 135、3月 160、4月 150 です。資料のほかの部分は変えないでください。",
    "concurrent-notes":
      "Support volume のスライドの発表者ノートの末尾に「7月に再確認する。」を追記してください。既存のノートはすべて残し、スライド自体は変えないでください。",
    "repair-overflow": overflowRequest.ja,
    ...workflowRequests.ja,
    ...documentRequests.ja,
    ...proposalRequests.ja,
  },
} as const satisfies Record<Language, Record<string, string>>;
export type Task = keyof (typeof requests)["en"];
export const tasks = Object.keys(requests.en) as Task[];
export const humanNote = "Owner: service team.";
export const requestedNote = phrases.en.note;

export function fixture(task: Task = "native-chart"): Deck {
  const heading = (id: string, title: string) =>
    createTextBox(
      id,
      createFrame(points(48), points(24), points(530), points(48)),
      createTextBody([createParagraph([createTextRun(title)])]),
    );
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("support", [heading("heading", "Support volume")]),
    createSlide("appendix", [heading("archive", "Last quarter")]),
  );
  deck.slides[0]!.notes = "Draft for review.";
  prepareFixture(task, deck);
  return deck;
}

// Compare the entire deck, allowing only the requested chart or notes change.
export function grade(task: Task, before: Deck, after: Deck, language: Language = "en"): string[] {
  const words = phrases[language];
  if (task === "repair-overflow") return gradeOverflow(before, after);
  if (isDocumentTask(task)) return gradeDocumentTask(task, before, after, language);
  // A task about the proposal rules is graded on the proposals themselves, which run.ts reads from the store.
  if (isProposalTask(task)) return ["Grade this task with gradeProposal."];
  if (task !== "native-chart" && task !== "concurrent-notes") return gradeWorkflow(task, before, after, language);
  const slide = after.slides.find((s) => s.id === "support");
  if (!slide) return ["The target slide is missing."];
  const original = before.slides[0]!;
  const expected = structuredClone(before);
  if (task === "concurrent-notes") {
    if (!original.notes?.includes(humanNote)) return ["The concurrent human edit was not exercised."];
    const suffix = slide.notes?.slice(original.notes.length) ?? "";
    // A Japanese sentence may follow the English notes directly.
    if (!slide.notes?.startsWith(original.notes) || (language === "en" && !/^\s/.test(suffix)) || suffix.trim() !== words.note)
      return ["The notes must retain the human edit and append the requested sentence."];
    expected.slides[0]!.notes = slide.notes;
  } else {
    const added = slide.elements.filter((el) => !original.elements.some((previous) => previous.id === el.id));
    const chart = added[0];
    if (added.length !== 1 || !isChartElement(chart)) return ["Expected one new editable chart."];
    const { data, frame } = chart;
    if (
      data.kind !== "bar" ||
      data.title !== words.chartTitle ||
      !isDeepStrictEqual(data.categories, words.months) ||
      data.series.length !== 1 ||
      !isDeepStrictEqual(data.series[0]?.values, [120, 135, 160, 150])
    )
      return ["The native chart type, title or data differs from the request."];
    const heading = original.elements[0]!.frame;
    if (
      frame.cx <= 0 ||
      frame.cy <= 0 ||
      frame.x < 0 ||
      frame.y < heading.y + heading.cy ||
      frame.x + frame.cx > before.slideSize.cx ||
      frame.y + frame.cy > before.slideSize.cy
    )
      return ["The chart must fit below the heading and inside the slide."];
    expected.slides[0]!.elements.splice(slide.elements.indexOf(chart), 0, chart);
  }
  return isDeepStrictEqual(expected, after) ? [] : ["Unrequested changes elsewhere in the deck."];
}

/** Record whether the final line names an issued proposal. The review queue separately determines which document can be graded. */
export function reportedProposal(answer: string, issued: readonly string[]): string | undefined {
  const last = answer.trim().split(/\r?\n/).at(-1)?.trim() ?? "";
  const id = last.replace(/^(`|\*\*)(.+)\1$/, "$2");
  return issued.includes(id) ? id : undefined;
}
