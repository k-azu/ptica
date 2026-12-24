// The person's edits from a view of the document, as the extension host applies them to the document session. It needs
// nothing of VS Code.
import { sameJson } from "@ptica/extension-office/app-api";
import { OperationError } from "@ptica/extension-office/model";
import { type AppliedEdit, toolError } from "@ptica/host-tools";
import type { DocumentView, OpenDocument } from "./open-documents.ts";
import type { HostArgs, HostResult } from "./protocol.ts";

/**
 * Applies an edit that the view wrote for `baseVersion`. An edit written for an earlier version is refused with
 * stale-write, and the view rebases it on what changed and sends it again.
 */
export async function applyViewEdit(
  model: Pick<OpenDocument, "session" | "images" | "stagedImages">,
  input: HostArgs<"transact">,
  { origin }: Pick<DocumentView, "origin">,
): Promise<HostResult<"transact">> {
  if (input.baseVersion !== model.session.editor.version)
    throw toolError("stale-write", "The document changed.", { version: model.session.editor.version });
  if (Object.keys(input.images).length) {
    const proposal = model.session.editor.propose({ baseVersion: input.baseVersion, operations: input.operations, origin: "user" });
    if (!proposal.preview) throw new OperationError(proposal.errors[0]!.code, proposal.errors.map(({ message }) => message).join(" / "));
    for (const [id, data] of Object.entries(input.images)) {
      if (!proposal.preview.assets.some((asset) => asset.id === id)) throw new Error("The document does not contain this image.");
      if (model.images[id] && !Buffer.from(model.images[id]).equals(data)) throw new Error("An image with this ID already exists.");
    }
  }
  // Typing that the view sends in several calls makes one step of undo, as in the view's own editor. Typing in the same
  // text in another view makes a step of its own.
  const mergeKey = input.mergeKey ? { mergeKey: `${origin}:${input.mergeKey}` } : {};
  Object.assign(model.stagedImages, input.images);
  let committed: AppliedEdit;
  try {
    committed = await model.session.apply(input.operations, input.baseVersion, { ...mergeKey, origin });
  } finally {
    for (const id of Object.keys(input.images)) delete model.stagedImages[id];
  }
  // The rules of the document can make something else of an edit that the view rebased, such as moving a line along.
  const same = sameJson(committed.operations, input.operations);
  return { version: committed.version, ...(same ? {} : { operations: [...committed.operations] }) };
}
