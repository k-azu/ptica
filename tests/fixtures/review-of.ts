// The input of the review screen for a set of edits, which the tests write as an agent sends them.
import { proposalUnits } from "@ptica/core/app-api";
import type { ReviewInput } from "@ptica/editor-ui";
import { Editor } from "@ptica/extension-office/app-api";
import { createDeckTools } from "@ptica/llm-tools";
import { toolValue } from "./tool-results.ts";

interface ReviewedEdits {
  /** When it arrived, in milliseconds since the epoch. */
  at: number;
  /** Every edit, also those of the review that this one revises. */
  edits: unknown[];
  label: string;
  request?: string;
  summary?: string;
  /** The review whose place this one takes. */
  revises?: ReviewInput;
}

let count = 0;

/** A review of the document of the editor as the edits would leave it. The document itself stays as it is. */
export function reviewOf(
  editor: Pick<Editor, "deck" | "version" | "propose">,
  { at, edits, label, revises, ...about }: ReviewedEdits,
): ReviewInput {
  // The edits expand into operations on a copy.
  const tools = createDeckTools(new Editor(editor.deck));
  const { changeId } = toolValue(tools.execute("edit_deck", { baseVersion: 0, title: label, edits }));
  const { before, operations } = tools.changes.get(changeId)!.steps[0]!;
  const { preview, changes } = editor.propose({ baseVersion: editor.version, operations: [...operations] });
  const id = `p${++count}`;
  const revisions = [...(revises?.revisions ?? []), { id, label, at }];
  const units = proposalUnits(before, operations);
  return {
    id,
    version: editor.version,
    title: label,
    ...about,
    revisions,
    kind: "single",
    proposals: [{ id, label, revisions }],
    partial: true,
    choices: [{ proposalId: id, variant: 0, label: "", after: preview!, changes, units }],
    waiting: 0,
  };
}
