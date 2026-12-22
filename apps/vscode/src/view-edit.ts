// The person's edits from a view of the document, as the extension host applies them to the document session. It needs
// nothing of VS Code, as proposal-decisions.ts.
import { sameJson } from "@ptica/extension-office/app-api";
import { ToolError, toolError } from "@ptica/host-tools";
import type { OpenDocument } from "./open-documents.ts";
import { acceptWithImages } from "./proposal-decisions.ts";
import type { HostArgs, HostResult } from "./protocol.ts";

/**
 * Applies an edit that the view wrote for `baseVersion`. An edit written for an earlier version is refused with
 * stale-write, and the view rebases it on what changed and sends it again. An accept in progress goes first, so that the
 * edit is not refused for good. `reload` takes the document of VS Code in again, after the Editor could not commit what
 * the host wrote (resync-required).
 */
export async function applyViewEdit(
  model: Pick<OpenDocument, "session" | "images" | "decisions">,
  input: HostArgs<"transact">,
  reload: () => void,
): Promise<HostResult<"transact">> {
  await model.decisions.settled();
  if (input.baseVersion !== model.session.editor.version)
    throw toolError("stale-write", "The document changed.", { version: model.session.editor.version });
  const proposal = model.session.editor.propose({ baseVersion: input.baseVersion, operations: input.operations, origin: "user" });
  if (!proposal.preview) throw new Error("Invalid operation.");
  for (const [id, data] of Object.entries(input.images)) {
    if (!proposal.preview.assets.some((asset) => asset.id === id)) throw new Error("The document does not contain this image.");
    if (model.images[id] && !Buffer.from(model.images[id]).equals(data)) throw new Error("An image with this ID already exists.");
  }
  // Typing that the view sends in several calls makes one step of undo, as in the view's own editor.
  const mergeKey = input.mergeKey ? { mergeKey: input.mergeKey } : {};
  try {
    await acceptWithImages(model, input.images, () => model.session.apply(input.operations, input.baseVersion, mergeKey));
  } catch (error) {
    if (error instanceof ToolError && error.body.code === "resync-required") reload();
    throw error;
  }
  // The rules of the document can make something else of an edit that the view rebased, such as moving a line along.
  const same = sameJson(proposal.operations, input.operations);
  return { version: model.session.editor.version, ...(same ? {} : { operations: proposal.operations! }) };
}
