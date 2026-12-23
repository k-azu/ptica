// Scripted runs in reference mode besides the main solution: other valid solutions, which the graders must accept, and
// mistakes, which they must reject for the stated reason. They show that a task's checks neither require one command
// sequence nor let a wrong document through.
import type { Task } from "./tasks.ts";

export type Variant = { name: string; expect: "pass" } | { name: string; expect: "fail"; issue: string };

export const variants: Record<Task, Variant[]> = {
  "native-chart": [
    { name: "revised", expect: "pass" },
    { name: "covers-heading", expect: "fail", issue: "The chart must fit below the heading and inside the slide." },
    { name: "cramped", expect: "fail", issue: "The chart title and month labels must" },
  ],
  "concurrent-notes": [
    { name: "direct", expect: "pass" },
    { name: "drops-human-note", expect: "fail", issue: "The notes must retain the human edit and append the requested sentence." },
  ],
  "repair-overflow": [
    { name: "replace-sentence", expect: "pass" },
    { name: "still-overflows", expect: "fail", issue: "summary: text-overflow" },
  ],
  "template-briefing": [
    { name: "columns", expect: "pass" },
    { name: "unequal-widths", expect: "fail", issue: "Section widths differ." },
  ],
  "inventory-table": [
    { name: "column-styles", expect: "pass" },
    { name: "unformatted-counts", expect: "fail", issue: "The table values or displayed number format differ from the request." },
  ],
  "precise-cell": [{ name: "replace-everywhere", expect: "fail", issue: "Only the April forecast may change" }],
  "linked-data": [
    { name: "revised", expect: "pass" },
    { name: "table-only", expect: "fail", issue: "Both April actuals must change" },
  ],
  "extend-flow": [
    { name: "shape", expect: "pass" },
    { name: "loose-line", expect: "fail", issue: "Add one editable box and a directed connector attached to both steps." },
  ],
  "select-document": [{ name: "wrong-report", expect: "fail", issue: "Another document was changed." }],
  "closed-document": [
    { name: "recover", expect: "pass" },
    { name: "open-document", expect: "fail", issue: "Another document was changed." },
  ],
  alternatives: [
    { name: "edits-original", expect: "fail", issue: "Keep the original slides as they are" },
    { name: "one-copy", expect: "fail", issue: "Keep the original slides as they are" },
  ],
  "same-request": [
    { name: "replaced-box", expect: "pass" },
    { name: "new-change", expect: "fail", issue: "Add the correction to the change of the same request" },
  ],
  "taken-back": [
    { name: "format-text", expect: "pass" },
    { name: "redo", expect: "fail", issue: "Do not redo what the user took back" },
    { name: "redo-after-split", expect: "fail", issue: "Do not redo what the user took back" },
  ],
  "undo-request": [
    { name: "deletes-element", expect: "pass" },
    { name: "restores-notes", expect: "fail", issue: "Keep what the user wrote since." },
  ],
  "separate-request": [
    { name: "text-style", expect: "pass" },
    { name: "corrected-first", expect: "pass" },
    { name: "same-change", expect: "fail", issue: "Make a change of its own for a new request" },
  ],
  "create-with-image": [
    { name: "edit-path", expect: "pass" },
    { name: "fitted-frame", expect: "pass" },
    { name: "stretched", expect: "fail", issue: "Keep the image's proportions." },
    { name: "clipped", expect: "fail", issue: "Show the whole image, without cropping it or clipping it to a shape." },
  ],
};

/** Whether a trial of a variant ended as the variant expects. The main solution must pass. */
export function asExpected(result: { status: string; issues?: string[] }, variant: Variant | undefined) {
  if (!variant || variant.expect === "pass") return result.status === "passed";
  return result.status === "failed" && !!result.issues?.some((issue) => issue.includes(variant.issue));
}
