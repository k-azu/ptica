import * as vscode from "vscode";
import { textTabCounts } from "./document-format.ts";
import { documents, type OpenDocument, viewTypeOf } from "./open-documents.ts";
import { waitingRenamePaths } from "./rename-handover.ts";
import type { SlideDocument } from "./slide-document.ts";
import { fileOf } from "./workspace-paths.ts";

// The checks before the extension writes a file: a save through VS Code, which also saves the other editors of the file,
// and the files that commands write, which must not be the files of open documents.

/** Another editor has the file of the document open, such as a text or hex editor, with its own copy of the file. */
export const otherEditorOpen = (document: SlideDocument) => {
  const uri = document.uri.toString();
  // VS Code loads no text of a binary file, such as a .ptica archive in a diff of Source Control, unless asked to open it
  // anyway, and has no copy to save then.
  const text = textTabCounts(
    document,
    vscode.workspace.textDocuments.some((open) => open.uri.toString() === uri),
  );
  return vscode.window.tabGroups.all.some((group) =>
    group.tabs.some(({ input }) => {
      if (input instanceof vscode.TabInputCustom) return input.viewType !== viewTypeOf(document) && input.uri.toString() === uri;
      if (input instanceof vscode.TabInputNotebook) return input.uri.toString() === uri;
      if (input instanceof vscode.TabInputText) return text && input.uri.toString() === uri;
      if (input instanceof vscode.TabInputNotebookDiff) return input.original.toString() === uri || input.modified.toString() === uri;
      if (input instanceof vscode.TabInputTextDiff) return text && (input.original.toString() === uri || input.modified.toString() === uri);
      // The merge editor, whose tab is in the proposed API, edits the file as its result.
      const result = (input as { result?: unknown } | undefined)?.result;
      return result instanceof vscode.Uri && result.toString() === uri;
    }),
  );
};
/**
 * Save a slide document through VS Code, which then moves its save point. VS Code also saves the other editors of the
 * file, which would write their copy and its unsaved changes over the slides, so another open editor stops the save.
 */
export async function saveThroughVsCode(document: SlideDocument): Promise<boolean> {
  if (otherEditorOpen(document))
    throw new Error(
      `${document.uri.path.split("/").pop()} is also open in another editor, which VS Code would save with the slides. Close it without saving its changes, then save the slides.`,
    );
  // VS Code reports a failure when another editor of the file saves nothing, such as a diff of an archive without its
  // text. The slides are saved when they have no unsaved edits.
  if ((await vscode.workspace.save(document.uri)) || !document.isDirty) return true;
  // After a rename that changes only the case of the name on Windows or macOS, VS Code keeps the editor at the old name
  // but no longer finds it by its URI. The save command saves it while it is the active editor.
  const active = vscode.window.tabGroups.activeTabGroup.activeTab?.input;
  if (!(active instanceof vscode.TabInputCustom) || active.uri.toString() !== document.uri.toString()) return false;
  await vscode.commands.executeCommand("workbench.action.files.save");
  return !document.isDirty;
}
/**
 * Refuse to write a file that its editor would not open, or the file of a document open in the slide editor, which would
 * keep its version, and whose unsaved edits would meet the written file. `action` names the command, such as "export to".
 * A file of `anyName` may have another extension, but not the one of slide documents of another kind.
 */
export async function checkOutput(target: vscode.Uri, extension: string, action: string, anyName = false): Promise<void> {
  const path = target.path.toLowerCase();
  const Action = `${action[0]!.toUpperCase()}${action.slice(1)}`;
  if (!anyName && !path.endsWith(extension)) throw new Error(`${Action} a ${extension} file.`);
  // The slide editor opens these files, and reads only their formats.
  const slides = path.endsWith(".ptica.json") ? ".ptica.json" : path.endsWith(".ptica") ? ".ptica" : undefined;
  if (slides && slides !== extension) throw new Error(`${Action} a ${extension} file that is not a ${slides} document.`);
  // A renamed document waits in its tab to open at the path, with its history.
  if ((await documentAt(target)) || (await fileOf(target, waitingRenamePaths())))
    throw new Error(`${target.path.split("/").pop()} is open in an editor. Close it, or ${action} another file.`);
}
/** The open document whose file is at the target, also under other letter cases on a file system that ignores them. */
export async function documentAt(target: vscode.Uri): Promise<OpenDocument | undefined> {
  const models = [...documents.values()];
  const uri = await fileOf(
    target,
    models.map((model) => model.document.uri),
  );
  return uri && models.find((model) => model.document.uri === uri);
}
