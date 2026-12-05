import type { DocumentData } from "@ptica/extension-office/document";
import * as vscode from "vscode";
import { MAX_BACKUP_BYTES } from "./document-backup.ts";
import {
  archiveFormat,
  checkFileSize,
  type DocumentFormat,
  limitSavedFile,
  MAX_DOCUMENT_FILE_BYTES,
  opensWithoutFile,
} from "./document-format.ts";
import { FileChangeReader, watchPatterns } from "./file-change-reader.ts";
import { documents, type OpenDocument } from "./open-documents.ts";
import { projectFormat } from "./project-format.ts";
import {
  hasUnsavedVersion,
  openedRename,
  renamedDocumentClosed,
  renamedDocumentReverted,
  takeRename,
  waitingRename,
} from "./rename-handover.ts";
import { showError } from "./show-error.ts";
import { SlideDocument, type SlideHistory } from "./slide-document.ts";
import { sameFile } from "./workspace-paths.ts";
import { otherEditorOpen } from "./write-checks.ts";

// The custom editors of slide documents: VS Code's callbacks to open, save, revert and back up a document, the watching
// of its file, and the replay of the history it opens with. Both formats open as custom documents: the extension keeps
// each version and its images, and writes the file to save. Editing a .ptica.json document does not rewrite its text.

/** What the editors need from the rest of the extension. */
export interface SlideEditorHost {
  createModel(document: SlideDocument): OpenDocument;
  /** Set up the view of a document in a panel. */
  resolveEditor(model: OpenDocument, panel: vscode.WebviewPanel): Promise<void>;
  requestView(model: OpenDocument, method: string): Promise<unknown>;
  /** Show a version that undo, redo or a read of the file restored in the views. */
  showVersion(model: OpenDocument, data: DocumentData): void;
  postFileState(model: OpenDocument): void;
}
type SlideEditEvent = vscode.CustomDocumentEditEvent<SlideDocument> | vscode.CustomDocumentContentChangeEvent<SlideDocument>;

// Weak, so that a document closed before its editor resolves leaves no history behind.
const restoringHistories = new WeakMap<SlideDocument, SlideHistory>();
// Reads of a changed file that finished, for the integration tests.
const reloads = new WeakMap<SlideDocument, number>();
/** Documents whose save point the replay of a history marks with a save that does not write the file. */
const restoringSavePoint = new Set<SlideDocument>();
export const reloadCount = (document: SlideDocument) => reloads.get(document) ?? 0;

const read = async (path: vscode.Uri, limit = MAX_DOCUMENT_FILE_BYTES) => {
  checkFileSize((await vscode.workspace.fs.stat(path)).size, limit);
  return vscode.workspace.fs.readFile(path);
};
const storage = {
  read,
  exists: async (path: vscode.Uri) => {
    try {
      await vscode.workspace.fs.stat(path);
      return true;
    } catch (error) {
      if (error instanceof vscode.FileSystemError && error.code === "FileNotFound") return false;
      throw error;
    }
  },
  write: async (path: vscode.Uri, bytes: Uint8Array) => {
    await vscode.workspace.fs.writeFile(path, bytes);
  },
  remove: async (path: vscode.Uri) => {
    await vscode.workspace.fs.delete(path);
  },
};
const projectFiles = {
  read: async (document: vscode.Uri, path: string) => vscode.workspace.fs.readFile(vscode.Uri.joinPath(document, "..", path)),
  write: async (document: vscode.Uri, path: string, bytes: Uint8Array) => {
    const file = vscode.Uri.joinPath(document, "..", path);
    await vscode.workspace.fs.createDirectory(vscode.Uri.joinPath(file, ".."));
    await vscode.workspace.fs.writeFile(file, bytes);
  },
  size: async (document: vscode.Uri, path: string) => {
    try {
      return (await vscode.workspace.fs.stat(vscode.Uri.joinPath(document, "..", path))).size;
    } catch (error) {
      if (error instanceof vscode.FileSystemError && error.code === "FileNotFound") return undefined;
      throw error;
    }
  },
};

/** Register the editors of .ptica archives and .ptica.json documents. */
export function registerSlideEditors(host: SlideEditorHost): vscode.Disposable[] {
  const disposables: vscode.Disposable[] = [];
  for (const [viewType, format] of [
    ["ptica.archive", () => limitSavedFile(archiveFormat())],
    ["ptica.editor", () => projectFormat(projectFiles)],
  ] as const) {
    const edits = new vscode.EventEmitter<SlideEditEvent>();
    disposables.push(
      edits,
      vscode.window.registerCustomEditorProvider(viewType, slideProvider(format, edits, host), {
        webviewOptions: { retainContextWhenHidden: true },
        supportsMultipleEditorsPerDocument: false,
      }),
    );
  }
  return disposables;
}

function slideProvider(
  format: () => DocumentFormat,
  edits: vscode.EventEmitter<SlideEditEvent>,
  host: SlideEditorHost,
): vscode.CustomEditorProvider<SlideDocument> {
  const flush = async (model: OpenDocument) => {
    if (model.panels.size) await host.requestView(model, "flush");
  };
  return {
    // VS Code takes each event by its kind: an edit with undo and redo, or a change that leaves the document unsaved
    // until a save or a revert. The API asks an editor to fire only one kind. VS Code 1.144, which the scenarios run,
    // handles both, and the save point of a dropped edit, the replay of a history and a failed revert rely on it.
    onDidChangeCustomDocument: edits.event as vscode.Event<vscode.CustomDocumentEditEvent<SlideDocument>>,
    openCustomDocument: async (uri, openContext) => {
      const documentFormat = format();
      // The history of a rename stays until the document opens, so that a failed open can be tried again. Only the
      // editor of its format takes it.
      const pending = waitingRename(uri, documentFormat.extension === ".ptica" ? "ptica.archive" : "ptica.editor");
      let bytes: Uint8Array = new Uint8Array();
      let readError: { error: unknown } | undefined;
      try {
        bytes = await read(uri, documentFormat.maxFileBytes);
      } catch (error) {
        readError = { error };
      }
      // A file that cannot be read opens from the history of a rename or from a backup, which `opensWithoutFile` decides.
      const opens = (history: boolean) =>
        !readError ||
        opensWithoutFile(readError.error, {
          history,
          backup: Boolean(openContext.backupId),
          missing: readError.error instanceof vscode.FileSystemError && readError.error.code === "FileNotFound",
        });
      if (!opens(Boolean(pending))) throw readError!.error;
      const transferred =
        pending &&
        (await takeRename(pending, uri, () => {
          if (!opens(false)) throw readError!.error;
        }));
      const backup = openContext.backupId && !transferred;
      const document = await SlideDocument.open(uri, bytes, storage, documentFormat, {
        // A backup can be a .ptica archive with all images, up to the limit of archives.
        backup: backup ? () => read(vscode.Uri.parse(openContext.backupId!), MAX_BACKUP_BYTES) : undefined,
        history: transferred?.history,
        moved: transferred?.adopt ?? false,
        report: (error) => showError(new Error(`${uri.path.split("/").pop()}: ${error instanceof Error ? error.message : String(error)}`)),
      });
      if (pending) openedRename(uri, pending);
      // A document restored from a backup has one unsaved version after the saved version. VS Code is told of the
      // edit between them, so that undo after a later edit does not return to VS Code's save point.
      const history = transferred?.history ?? (backup ? document.captureHistory() : undefined);
      if (history) restoringHistories.set(document, history);
      const model = host.createModel(document);
      model.restoringHistory = Boolean(history);
      document.onEdit = (edit) => {
        edits.fire({ document, ...edit });
        host.postFileState(model);
        model.autoSave?.changed();
      };
      document.onRestore = (data) => {
        host.showVersion(model, data);
        // After the content, so that the view shows the restored version first.
        host.postFileState(model);
        model.autoSave?.changed();
      };
      const watch = watchFile(model, documentFormat.extension, host);
      document.onChangedOnDisk = () => watch.changed(uri);
      document.onSavePointDropped = () => edits.fire({ document });
      document.onDispose = () => {
        renamedDocumentClosed(document);
        watch.dispose();
        model.autoSave?.dispose();
        if (documents.get(uri.toString()) === model) documents.delete(uri.toString());
      };
      documents.set(uri.toString(), model);
      return document;
    },
    resolveCustomEditor: async (document, panel) => {
      const model = documents.get(document.uri.toString())!;
      try {
        await host.resolveEditor(model, panel);
      } catch (error) {
        // The unsaved edits of a history still reach VS Code as a change, so that it backs them up and asks to save them.
        const history = restoringHistories.get(document);
        if (history) {
          restoringHistories.delete(document);
          model.restoringHistory = false;
          if (hasUnsavedVersion(history)) edits.fire({ document });
        }
        throw error;
      }
      const history = restoringHistories.get(document);
      if (!history) return;
      restoringHistories.delete(document);
      void (async () => {
        await model.ready.get(panel)!.promise;
        await replayHistory(document, history, edits);
        host.postFileState(model);
      })()
        .catch(showError)
        .finally(() => {
          model.restoringHistory = false;
          model.autoSave?.changed();
          host.postFileState(model);
          // A change on disk that the document at the old path had not read yet. A file that did not change is not read
          // again.
          if (document.changedOnDisk) document.onChangedOnDisk();
        });
    },
    saveCustomDocument: async (document, token) => {
      if (restoringSavePoint.has(document)) return;
      const model = documents.get(document.uri.toString())!;
      await flush(model);
      await document.save(token);
      host.postFileState(model);
    },
    saveCustomDocumentAs: async (document, target, token) => {
      await flush(documents.get(document.uri.toString())!);
      await document.saveAs(target, token);
    },
    revertCustomDocument: async (document) => {
      try {
        await document.revert();
        renamedDocumentReverted(document);
      } catch (error) {
        // The renamed document has taken over the content.
        if (error instanceof vscode.FileSystemError && error.code === "FileNotFound" && (await document.moved().catch(() => false))) return;
        // VS Code reverts a document closed without saving, and closes its editor without waiting for the revert. A
        // document that no tab shows keeps nothing unsaved.
        if (await tabClosed(document.uri)) return;
        // VS Code returns to its save point without waiting for the revert, so it is told that the document keeps its
        // unsaved edits, and the reason is shown.
        document.keepEditsAtSavePoint();
        edits.fire({ document });
        showError(
          new Error(`Cannot revert ${document.uri.path.split("/").pop()}: ${error instanceof Error ? error.message : String(error)}`),
        );
        throw error;
      }
      const model = documents.get(document.uri.toString());
      if (model) host.postFileState(model);
    },
    backupCustomDocument: async (document, backupContext, token) => {
      await flush(documents.get(document.uri.toString())!);
      return document.backup(backupContext.destination, token);
    },
  };
}

/**
 * Read the file of a document again when it changes on disk. VS Code does not watch the file of a custom document.
 * Changes on disk, such as from Git, appear while the document has no unsaved edits. The images of a .ptica.json
 * document may arrive after its text.
 */
function watchFile(model: OpenDocument, extension: string, host: SlideEditorHost): { changed(file: vscode.Uri): void; dispose(): void } {
  const document = model.document;
  const uri = document.uri;
  const folder = vscode.Uri.joinPath(uri, "..");
  const assets = vscode.Uri.joinPath(folder, "assets");
  const images = extension === ".ptica.json";
  const inWorkspace = uri.scheme === "file" && vscode.workspace.getWorkspaceFolder(uri) !== undefined;
  const watchers = watchPatterns(inWorkspace, images).map(({ folder: path, pattern }) =>
    vscode.workspace.createFileSystemWatcher(new vscode.RelativePattern(path ? vscode.Uri.joinPath(folder, path) : folder, pattern)),
  );
  // Images that changed, which the document reads again when it uses them.
  const changedImages: vscode.Uri[] = [];
  // The error of a failed read is shown once until the file changes again.
  let reported = false;
  const finished = () => reloads.set(document, (reloads.get(document) ?? 0) + 1);
  const reader = new FileChangeReader(
    async () => {
      // When the file differs from the saved version, edits still in the view reach the document first, so that
      // they count as unsaved. During IME composition, the file is read later. The view is not asked after the
      // extension's own saves.
      // A view that does not answer is asked again later.
      const settle = async () => !model.panels.size || Boolean(await host.requestView(model, "auto_save_ready").catch(() => false));
      // The document keeps the changes until it has checked them.
      if (!(await document.reload(settle, changedImages.splice(0)))) return false;
      host.postFileState(model);
      finished();
      return true;
    },
    (error) => {
      if (!reported) showError(new Error(`Cannot read the changed file: ${error instanceof Error ? error.message : String(error)}`));
      reported = true;
      finished();
    },
  );
  const changed = (file: vscode.Uri) => {
    // A change to an image also reads a file that could not be read for want of it. After a rename that changes only the
    // case of a name on Windows or macOS, the document stays at the old path, and the changes come with the new one.
    if (images && sameFile(vscode.Uri.joinPath(file, ".."), assets)) changedImages.push(file);
    else if (sameFile(file, uri)) reported = false;
    else return;
    reader.changed();
  };
  for (const watcher of watchers) {
    watcher.onDidChange(changed);
    watcher.onDidCreate(changed);
  }
  return {
    changed,
    dispose: () => {
      reader.dispose();
      for (const watcher of watchers) watcher.dispose();
    },
  };
}

/**
 * Tell VS Code of the edits of a history that a document opened with, from the saved version, and mark the save point on
 * VS Code's stack too. The save that marks it does not write the file. A history that holds its saved version has no
 * edit before its first version. Without a saved version, the first version is a change that undo does not reverse.
 */
async function replayHistory(document: SlideDocument, history: SlideHistory, edits: vscode.EventEmitter<SlideEditEvent>): Promise<void> {
  const savedIndex = history.saved ? history.states.indexOf(history.saved) : -1;
  const start = SlideDocument.historyStart(history);
  const markSavePoint = async () => {
    restoringSavePoint.add(document);
    try {
      await vscode.workspace.save(document.uri);
    } finally {
      restoringSavePoint.delete(document);
    }
  };
  // VS Code shows a document opened from a backup as unsaved until it has edits or saves, also when the backup could not
  // be restored and the document opened from its file. VS Code would save another editor of the file too, and then the
  // document stays unsaved.
  if (savedIndex === start - 1 && start === history.states.length && !otherEditorOpen(document)) await markSavePoint();
  for (let index = start; index < history.states.length; index++) {
    const edit = document.historyEdit(history, index);
    edits.fire(edit ? { document, ...edit } : { document });
    if (index !== savedIndex) continue;
    // Without the save point, VS Code would show the first version as saved, so it shows the document as unsaved until
    // a save instead.
    if (otherEditorOpen(document)) edits.fire({ document });
    else await markSavePoint();
  }
}

/**
 * Whether no tab shows the document. VS Code closes the tab of a document closed without saving right after it reverts
 * the document, which is waited for, up to a time that a busy extension host leaves to VS Code.
 */
function tabClosed(uri: vscode.Uri): Promise<boolean> {
  const shown = () =>
    vscode.window.tabGroups.all.some((group) =>
      group.tabs.some(({ input }) => input instanceof vscode.TabInputCustom && input.uri.toString() === uri.toString()),
    );
  return new Promise<boolean>((resolve) => {
    if (!shown()) return resolve(true);
    const done = (value: boolean) => {
      clearTimeout(timer);
      listener.dispose();
      resolve(value);
    };
    const timer = setTimeout(() => done(!shown()), 2000);
    const listener = vscode.window.tabGroups.onDidChangeTabs(() => {
      if (!shown()) done(true);
    });
  });
}
