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
    { name: "new-proposal", expect: "fail", issue: "Revise the existing pending draft." },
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
  "select-document": [{ name: "wrong-report", expect: "fail", issue: "A proposal was made in an unrelated document." }],
  "after-approval": [
    { name: "text-style", expect: "pass" },
    { name: "no-render", expect: "fail", issue: "The approved slide was not rendered before the final proposal." },
  ],
  "closed-document": [
    { name: "recover", expect: "pass" },
    { name: "open-document", expect: "fail", issue: "A proposal was made in an unrelated document." },
  ],
  "two-variants": [
    { name: "revised", expect: "pass" },
    { name: "two-proposals", expect: "fail", issue: "Offer the alternatives as variants of one proposal" },
  ],
  "revise-pending": [
    { name: "replaced-box", expect: "pass" },
    { name: "new-proposal", expect: "fail", issue: "Revise the pending proposal of the same request" },
  ],
  "declined-part": [
    { name: "format-text", expect: "pass" },
    { name: "redo-declined", expect: "fail", issue: "Do not propose the declined part again" },
    { name: "redo-elsewhere", expect: "fail", issue: "Do not propose the declined part again" },
  ],
  "stale-proposal": [
    { name: "keep-waiting", expect: "pass" },
    { name: "repropose", expect: "fail", issue: "Do not propose the heading the user replaced a second time." },
    { name: "names-longer-id", expect: "fail", issue: "Withdraw the proposal that needs rebuilding, or tell the user" },
  ],
  "build-on-pending": [
    { name: "update-content", expect: "pass" },
    { name: "revision", expect: "fail", issue: "Build on the pending proposal of the earlier request with after" },
    { name: "revise-continuation", expect: "pass" },
    { name: "stack-continuation", expect: "fail", issue: "Build on the pending proposal of the earlier request with after" },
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
