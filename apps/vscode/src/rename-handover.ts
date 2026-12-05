import * as vscode from "vscode";
import { documents, type OpenDocument, viewTypeOf } from "./open-documents.ts";
import { showError } from "./show-error.ts";
import type { SlideDocument, SlideHistory } from "./slide-document.ts";
import { existsAs, sameFile } from "./workspace-paths.ts";

// The unsaved edits and the undo history of slide documents through renames of their files or folders. VS Code creates a
// custom document again at the new path, and opens it only when its tab is shown. The extension takes the history of
// each open document that a rename moves, and the document at the new path opens with it.

/**
 * The history of a renamed document, until a document opens at the new path. VS Code keeps the document at the old path
 * open during the rename, and the edits made in it are taken when it closes or the new document opens. `confirmed` is
 * set once the rename has happened. A rename may take long, such as a move to another drive, so the history is kept
 * without a time limit, as VS Code keeps its own backups of renamed documents. `adopt` is set for a .ptica.json moved to
 * another folder without its images, which it writes there when it opens.
 */
export interface RenamedDocument {
  history: SlideHistory;
  /** The document at the old path, whose history is taken again while it stays open, with the edits made since. */
  document?: SlideDocument;
  source: vscode.Uri;
  viewType: string;
  confirmed: boolean;
  adopt: boolean;
}
/** The histories of renamed documents, by the new URI. */
const renamedDocuments = new Map<string, RenamedDocument>();
// Documents whose file is being renamed, or a folder of it. VS Code then reverts the document at the old path.
const movedAway = new WeakSet<SlideDocument>();
/** Edits still in the view of a document reach it, so that the history holds them. */
let flushView: (model: OpenDocument) => Promise<unknown> = async () => {};
/** A rename that did not happen leaves the document at its path. */
function stay(document: SlideDocument): void {
  movedAway.delete(document);
  document.stay();
}
export const hasUnsavedVersion = (history: SlideHistory) => history.states[history.index] !== history.saved;
const parentOf = (uri: string) => uri.slice(0, uri.lastIndexOf("/"));
const within = (key: string, uri: vscode.Uri) => key === uri.toString() || key.startsWith(`${uri.toString()}/`);
// A later operation on its paths shows that a rename did not happen: the file at the old path is deleted, or a file is
// created at the new path. The history is then dropped, so that it does not reach another file at the new path.
function dropUnconfirmed(uris: readonly vscode.Uri[], at: "source" | "target"): void {
  for (const [key, entry] of [...renamedDocuments]) {
    if (entry.confirmed || !uris.some((uri) => within(at === "source" ? entry.source.toString() : key, uri))) continue;
    renamedDocuments.delete(key);
    if (entry.document) stay(entry.document);
  }
}
// The edits made at the old path after the history was taken, as during a move to another drive.
async function retake(entry: RenamedDocument): Promise<void> {
  const old = entry.document && documents.get(entry.document.uri.toString());
  if (!old || old.document !== entry.document || !movedAway.has(old.document)) return;
  if (old.panels.size) await flushView(old).catch(() => {});
  entry.history = await old.document.captureSettledHistory();
}
// VS Code opens the document at the new path of a rename only when its tab is shown. Until then, VS Code does not count
// its edits as unsaved, does not back them up, and does not ask to save them when it closes, and a .ptica.json moved
// without its images does not write them next to it. Such a document is therefore opened behind the editor in front of
// its group, which stays in front.
// Each document is opened once. One that cannot open opens when its tab is shown, as VS Code does.
const opened = new WeakSet<RenamedDocument>();
const tabUri = ({ input }: vscode.Tab) =>
  input instanceof vscode.TabInputCustom || input instanceof vscode.TabInputText ? input.uri.toString() : undefined;
async function openRenamed(): Promise<void> {
  for (const [key, entry] of renamedDocuments) {
    if (!entry.confirmed || !(hasUnsavedVersion(entry.history) || entry.adopt) || documents.has(key) || opened.has(entry)) continue;
    const tabs = vscode.window.tabGroups.all.flatMap((group) => group.tabs);
    // VS Code shows the tab at the old path in front while it replaces it, until it closes it.
    if (tabs.some((tab) => tabUri(tab) === entry.source.toString())) continue;
    const group = vscode.window.tabGroups.all.find((candidate) =>
      candidate.tabs.some(({ input }) => input instanceof vscode.TabInputCustom && input.uri.toString() === key),
    );
    if (!group) continue;
    opened.add(entry);
    try {
      const front = group.activeTab;
      const options = { viewColumn: group.viewColumn, preserveFocus: true, preview: false };
      await vscode.commands.executeCommand("vscode.openWith", vscode.Uri.parse(key), entry.viewType, options);
      // The API reopens editors of files and diffs. Another editor in front, such as a webview or a terminal, cannot be
      // brought back, and the document stays in front of it.
      const input = front?.input;
      const shown = { ...options, preview: front?.isPreview ?? false };
      if (input instanceof vscode.TabInputText) await vscode.window.showTextDocument(input.uri, shown);
      else if (input instanceof vscode.TabInputTextDiff || input instanceof vscode.TabInputNotebookDiff)
        await vscode.commands.executeCommand("vscode.diff", input.original, input.modified, front!.label, shown);
      else if (input instanceof vscode.TabInputNotebook)
        await vscode.commands.executeCommand("vscode.openWith", input.uri, input.notebookType, shown);
      else if (input instanceof vscode.TabInputCustom && input.uri.toString() !== key)
        await vscode.commands.executeCommand("vscode.openWith", input.uri, input.viewType, shown);
    } catch (error) {
      showError(error);
    }
  }
}

/** Take the histories of open documents that renames move, and open them at their new paths. */
export function registerRenameHandover(flush: (model: OpenDocument) => Promise<unknown>): vscode.Disposable[] {
  flushView = flush;
  return [
    vscode.window.tabGroups.onDidChangeTabs(({ closed }) => {
      // A renamed document whose tab closes before it opens was never shown, and VS Code did not ask to save it.
      // Reopening the file in another editor closes the tab too. A rename that replaces the file of an open document
      // closes the tab of that document, while the tab of the renamed one stays at the old path or the new one.
      const tabs = vscode.window.tabGroups.all.flatMap((group) => group.tabs);
      for (const { input } of closed) {
        if (!(input instanceof vscode.TabInputCustom)) continue;
        const entry = renamedDocuments.get(input.uri.toString());
        if (!entry || entry.viewType !== input.viewType || documents.has(input.uri.toString())) continue;
        if (tabs.some((tab) => tabUri(tab) === input.uri.toString() || tabUri(tab) === entry.source.toString())) continue;
        renamedDocuments.delete(input.uri.toString());
        if (hasUnsavedVersion(entry.history))
          void vscode.window.showWarningMessage(
            `The unsaved edits of ${input.uri.path.split("/").pop()} were discarded with its tab, which closed before it was shown after a rename.`,
          );
      }
      void openRenamed();
    }),
    vscode.workspace.onDidRenameFiles(({ files }) => {
      for (const { newUri } of files) {
        const target = newUri.toString();
        for (const [key, entry] of renamedDocuments) {
          if (key !== target && !key.startsWith(`${target}/`)) continue;
          entry.confirmed = true;
        }
      }
      void openRenamed();
    }),
    vscode.workspace.onDidDeleteFiles(({ files }) => dropUnconfirmed(files, "source")),
    vscode.workspace.onDidCreateFiles(({ files }) => dropUnconfirmed(files, "target")),
    vscode.workspace.onWillRenameFiles((event) => {
      event.waitUntil(
        (async () => {
          for (const { oldUri, newUri } of event.files) {
            const source = oldUri.toString();
            // A history that waits for its tab moves with a second rename, which leaves no file at the path before it.
            for (const [key, entry] of [...renamedDocuments]) {
              if (key !== source && !key.startsWith(`${source}/`)) continue;
              const target = newUri.toString() + key.slice(source.length);
              // VS Code keeps the tab where the history waits when the rename changes only the case of a path that it
              // takes for the same file.
              if (sameFile(vscode.Uri.parse(key), vscode.Uri.parse(target))) continue;
              renamedDocuments.delete(key);
              // A history renamed to another format stays behind, as an open document renamed to it does.
              const extension = entry.viewType === "ptica.archive" ? ".ptica" : ".ptica.json";
              if (!vscode.Uri.parse(target).path.toLowerCase().endsWith(extension)) {
                if (hasUnsavedVersion(entry.history))
                  showError(
                    new Error(
                      `Cannot keep the unsaved edits of ${entry.source.path.split("/").pop()} after the rename: ${vscode.Uri.parse(target).path.split("/").pop()} is not a ${extension} file.`,
                    ),
                  );
                continue;
              }
              renamedDocuments.set(target, {
                ...entry,
                source: vscode.Uri.parse(key),
                confirmed: false,
                adopt: entry.adopt || (entry.viewType === "ptica.editor" && key === source && parentOf(key) !== parentOf(target)),
              });
            }
            for (const [key, model] of documents) {
              // A renamed folder moves the open documents in it.
              if (key !== source && !key.startsWith(`${source}/`)) continue;
              const target = vscode.Uri.parse(newUri.toString() + key.slice(source.length));
              // VS Code keeps the document open at the old path, with its edits, when the rename changes only the case of
              // a path that it takes for the same file, as on Windows and macOS. Its saves write the renamed file.
              if (sameFile(model.document.uri, target)) continue;
              try {
                // Edits still in the view and saves that have started reach the document first. A view that does not
                // answer, such as during IME composition, keeps its last input.
                if (model.panels.size) await flushView(model).catch(() => {});
                // VS Code checks the new path before it asks the extension, so a file there is one that the rename replaces.
                const document = model.document;
                const otherFormat = !target.path.toLowerCase().endsWith(document.extension);
                // A save during the rename no longer writes a file at the old path. The history waits for the saves
                // that have started, also for a document renamed to another format.
                const history = await document.captureSettledHistory(otherFormat ? undefined : target);
                // A document renamed to another format opens from its file, in another editor.
                if (otherFormat) {
                  if (document.isDirty) throw new Error(`${target.path.split("/").pop()} is not a ${document.extension} file.`);
                  continue;
                }
                movedAway.add(document);
                renamedDocuments.set(target.toString(), {
                  history,
                  document,
                  source: document.uri,
                  viewType: viewTypeOf(document),
                  confirmed: false,
                  // A renamed folder takes the images with the file.
                  adopt: document.extension === ".ptica.json" && key === source && parentOf(key) !== parentOf(target.toString()),
                });
              } catch (error) {
                // The other documents are still handed over.
                showError(
                  new Error(
                    `Cannot keep the unsaved edits of ${model.document.uri.path.split("/").pop()} after the rename: ${error instanceof Error ? error.message : String(error)}`,
                  ),
                );
              }
            }
          }
        })(),
      );
    }),
  ];
}

/** The history that waits for a document of the view type to open at the URI. */
export function waitingRename(uri: vscode.Uri, viewType: string): RenamedDocument | undefined {
  const waiting = renamedDocuments.get(uri.toString());
  return waiting?.viewType === viewType ? waiting : undefined;
}
/**
 * The history for the document that opens at the new path of a rename, with the edits made at the old path since it
 * was taken. A file at the old path means that the rename did not happen, or that the file came back, and the history
 * is dropped: `check` runs then, and throws when the document cannot open from its file, before the loss of unsaved
 * edits is reported. A file at the new path that changed after the rename is reported as a change on disk when the
 * document saves.
 */
export async function takeRename(entry: RenamedDocument, uri: vscode.Uri, check: () => void): Promise<RenamedDocument | undefined> {
  if (await existsAs(entry.source, uri)) {
    const unsaved = hasUnsavedVersion(entry.history);
    renamedDocuments.delete(uri.toString());
    if (entry.document) stay(entry.document);
    check();
    if (unsaved)
      showError(
        new Error(
          `${uri.path.split("/").pop()} opens from its file, without the unsaved edits from before the rename, because a file is at its old path.`,
        ),
      );
    return undefined;
  }
  await retake(entry);
  return entry;
}
/** The document at the new path opened, and the history that waited for it is done. */
export function openedRename(uri: vscode.Uri, entry: RenamedDocument): void {
  if (renamedDocuments.get(uri.toString()) === entry) renamedDocuments.delete(uri.toString());
}
/**
 * VS Code closes the document at the old path of a rename when it has no unsaved edits for VS Code, which may be before
 * the document at the new path opens.
 */
export function renamedDocumentClosed(document: SlideDocument): void {
  if (movedAway.has(document))
    for (const entry of renamedDocuments.values()) if (entry.document === document) entry.history = document.captureHistory();
}
/** A revert asked for at the old path of a rename leaves the history taken before it. */
export function renamedDocumentReverted(document: SlideDocument): void {
  for (const entry of renamedDocuments.values()) if (entry.document === document) delete entry.document;
}
/** A rename from the view failed, and the document stays at its path. */
export function renameFailed(target: vscode.Uri, document: SlideDocument): void {
  renamedDocuments.delete(target.toString());
  stay(document);
}
/** The paths where renamed documents wait in their tabs to open with their histories. */
export function waitingRenamePaths(): vscode.Uri[] {
  return [...renamedDocuments].filter(([, entry]) => entry.confirmed).map(([key]) => vscode.Uri.parse(key));
}
