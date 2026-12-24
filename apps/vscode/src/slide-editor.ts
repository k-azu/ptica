import { DEFAULT_MAX_DOCUMENT_BYTES } from "@ptica/document";
import * as vscode from "vscode";
import { tellFailure } from "./failures.ts";
import { FileChangeReader, watchPattern } from "./file-change-reader.ts";
import { askAboutConflict, documents, type OpenDocument, tellFileRead } from "./open-documents.ts";
import type { FailedOperation } from "./protocol.ts";
import {
  checkFileSize,
  type DocumentData,
  decodeArchive,
  FileConflictError,
  MAX_DOCUMENT_FILE_BYTES,
  parseBackupId,
  SlideDocument,
  type Storage,
  type Unsaved,
} from "./slide-document.ts";

// The custom editor of .ptica documents: VS Code's callbacks to open, save, revert and back up a document, the watching
// of its file, and the agreement with VS Code on whether it has unsaved edits.

export const SLIDE_EDITOR = "ptica.archive";

/** Sets the context with which package.json shows the commands that need an open document. */
const offerCommands = () => void vscode.commands.executeCommand("setContext", "ptica.documentOpen", documents.size > 0);

/** What the editor needs from the rest of the extension. */
export interface SlideEditorHost {
  createModel(document: SlideDocument): OpenDocument;
  /** Set up the view of a document in a panel. */
  resolveEditor(model: OpenDocument, panel: vscode.WebviewPanel): Promise<void>;
  /**
   * Lets the edits that the person has finished in the views reach the document. It does not wait for a composition or a
   * drag that goes on, whose edits come with a later save.
   */
  settle(model: OpenDocument): Promise<void>;
  /** Whether the person neither composes text nor drags, and the views have no edits that the document does not have. */
  idle(model: OpenDocument): Promise<boolean>;
  /** Show a version that undo, redo or a read of the file restored in the views. */
  showVersion(model: OpenDocument, data: DocumentData): void;
  postFileState(model: OpenDocument): void;
}
type SlideChange = vscode.CustomDocumentEditEvent<SlideDocument> | vscode.CustomDocumentContentChangeEvent<SlideDocument>;

// Reads of a changed file that finished, for the integration tests.
const reloads = new WeakMap<SlideDocument, number>();
export const reloadCount = (document: SlideDocument) => reloads.get(document) ?? 0;

const fileName = (uri: vscode.Uri) => uri.path.split("/").pop();
const notFound = (error: unknown) => error instanceof vscode.FileSystemError && error.code === "FileNotFound";
const read = async (uri: vscode.Uri, limit = MAX_DOCUMENT_FILE_BYTES) => {
  checkFileSize((await vscode.workspace.fs.stat(uri)).size, limit);
  return vscode.workspace.fs.readFile(uri);
};
const storage: Storage = {
  read,
  exists: async (uri) => {
    try {
      await vscode.workspace.fs.stat(uri);
      return true;
    } catch (error) {
      if (notFound(error)) return false;
      throw error;
    }
  },
  write: async (uri, bytes) => {
    await vscode.workspace.fs.writeFile(uri, bytes);
  },
  remove: async (uri) => {
    await vscode.workspace.fs.delete(uri);
  },
};

/** The documents whose last save failed, which the person has been told of. */
const refused = new WeakSet<SlideDocument>();
/**
 * Save a document through VS Code, which then moves its save point. VS Code reports a failure when another editor of the
 * file saves nothing, so the document is saved when it has no unsaved edits. Returns false after a save that failed, which
 * the person has been told of.
 */
export async function saveThroughVsCode(document: SlideDocument): Promise<boolean> {
  refused.delete(document);
  const saved = await vscode.workspace.save(document.uri).then(undefined, (error: unknown) => {
    if (refused.has(document)) return undefined;
    throw error;
  });
  return Boolean(saved) || !document.isDirty;
}

/** Tells of a refused save where no view of the document can ask, since another tab covers it. Once for each content of the file. */
const told = new WeakMap<SlideDocument, number>();
async function tellHidden({ document, views }: OpenDocument): Promise<void> {
  const id = document.conflict?.id;
  if (id === undefined || told.get(document) === id || [...views].some(({ panel }) => panel.visible)) return;
  told.set(document, id);
  const show = "Show Document";
  void vscode.window
    .showWarningMessage(`${fileName(document.uri)} is not saved, because its file changed in another place.`, show)
    .then((action) => {
      if (action === show) [...views][0]?.panel.reveal();
    });
}

/** Register the editor of .ptica documents. */
export function registerSlideEditor(host: SlideEditorHost): vscode.Disposable[] {
  const changes = new vscode.EventEmitter<SlideChange>();

  // VS Code decides whether a document has unsaved edits from its own undo stack, which the extension does not see, and
  // the two can disagree. VS Code keeps the position of its save point when an edit drops the edits after it, counts the
  // edits made during a save as saved, shows a backup as saved after an edit and its undo, and returns to its save point
  // when a revert or a rename fails. A document that VS Code shows as saved closes without a prompt and gets no backup.
  // So the extension compares instead of following VS Code's stack: when the document has unsaved edits and its tab shows
  // none, it reports a change of content, which keeps the document unsaved in VS Code until a save or a revert. Each time
  // VS Code comes to show a document as saved, its tab changes, so the extension compares a moment after a change of the
  // tab. It does not compare after an edit, where a VS Code that is slow to take the edit in would still show the tab as
  // saved, and an edit drops a comparison that is due for the same reason. Taking an edit in leaves VS Code showing the
  // document as unsaved, or changes its tab, which the extension compares after.
  //
  // A change of content also keeps VS Code's undo from showing the saved version as saved. So the extension compares
  // after undo and redo too, and a save that writes nothing then takes VS Code to the saved version.
  const checks = new Map<SlideDocument, ReturnType<typeof setTimeout>>();
  const cancelCheck = (document: SlideDocument) => {
    clearTimeout(checks.get(document));
    checks.delete(document);
  };
  /** The documents without an edit since their last backup. */
  const backedUp = new WeakSet<SlideDocument>();
  // VS Code shows a document as saved as soon as its revert starts.
  const reverting = new Set<SlideDocument>();
  // Another custom editor, such as a hex editor, can show the same file in a tab of its own.
  const isSlideTab = (input: unknown): input is vscode.TabInputCustom =>
    input instanceof vscode.TabInputCustom && input.viewType === SLIDE_EDITOR;
  const tabOf = (document: SlideDocument) =>
    vscode.window.tabGroups.all
      .flatMap((group) => group.tabs)
      .find(({ input }) => isSlideTab(input) && input.uri.toString() === document.uri.toString());
  /** The documents whose next save only tells VS Code that they show the saved version. */
  const agreeing = new Set<SlideDocument>();
  const compareLater = (document: SlideDocument) => {
    clearTimeout(checks.get(document));
    checks.set(
      document,
      setTimeout(() => {
        checks.delete(document);
        const model = documents.get(document.uri.toString());
        // The tab is found by its URI, where another document may have opened since.
        const shown = tabOf(document)?.isDirty;
        if (model?.document !== document || reverting.has(document) || shown === undefined || shown === document.isDirty) return;
        if (document.isDirty) changes.fire({ document });
        else {
          agreeing.add(document);
          const done = () => void agreeing.delete(document);
          void vscode.workspace.save(document.uri).then(done, done);
        }
      }, 300),
    );
  };
  // The unsaved edits of documents whose save before a rename failed, by the URI that the rename gives them. They open
  // with the document at that URI once the file has moved there.
  const carried = new Map<string, { unsaved: Unsaved; source: SlideDocument; failure: { error: unknown } | undefined }>();
  // A rename that failed leaves the file of its document in place, and the edits stay with that document. A rename
  // that changes only the case of a path counts as done, since the old path still finds the file where paths ignore
  // case. So does a file that cannot be checked, which keeps the edits.
  const renameFailed = async (target: string, source: SlideDocument) =>
    target.toLowerCase() !== source.uri.toString().toLowerCase() && (await storage.exists(source.uri).catch(() => false));

  /** What failed while documents opened, until they have a view that tells of it. */
  const opening = new WeakMap<SlideDocument, { operation: FailedOperation; error: unknown }[]>();

  const provider: vscode.CustomEditorProvider<SlideDocument> = {
    // VS Code takes each event by its kind: an edit with undo and redo, or a change of content. The API asks an editor to
    // fire only one kind. VS Code 1.144, which the scenarios run, handles both.
    onDidChangeCustomDocument: changes.event as vscode.Event<vscode.CustomDocumentEditEvent<SlideDocument>>,
    openCustomDocument: async (uri, openContext) => {
      const entry = carried.get(uri.toString());
      carried.delete(uri.toString());
      const moved = entry && !(await renameFailed(uri.toString(), entry.source)) ? entry.unsaved : undefined;
      const backup = openContext.backupId ? parseBackupId(openContext.backupId) : undefined;
      let unread: { error: unknown } | undefined;
      const document = await SlideDocument.open(uri, storage, {
        unsaved:
          moved ??
          (backup && {
            ...backup,
            // A backup holds all images, up to the limit of archives.
            data: async () => decodeArchive(await read(vscode.Uri.parse(backup.file), DEFAULT_MAX_DOCUMENT_BYTES)),
          }),
        report: (error) => {
          unread = { error };
        },
      });
      const model = host.createModel(document);
      document.onEdit = (edit, merged) => {
        // An edit that joined the last one is in VS Code's undo stack already, and its redo returns to the latest version.
        // VS Code takes its last backup for current until it hears of another change, though.
        if (!merged) {
          cancelCheck(document);
          changes.fire({ document, ...edit });
        } else if (backedUp.has(document)) changes.fire({ document });
        backedUp.delete(document);
        host.postFileState(model);
      };
      document.onRestore = (data) => {
        host.showVersion(model, data);
        // After the content, so that the view shows the restored version first.
        host.postFileState(model);
        if (!document.isDirty) compareLater(document);
      };
      const watch = watchFile(model, host);
      document.onChangedOnDisk = watch.changed;
      document.onDispose = () => {
        watch.dispose();
        cancelCheck(document);
        if (documents.get(uri.toString()) === model) documents.delete(uri.toString());
        offerCommands();
        // The edits kept for a rename that failed go with the document. After a rename, they wait for the new path.
        for (const [target, entry] of carried)
          if (entry.source === document)
            void renameFailed(target, document).then((failed) => {
              if (failed && carried.get(target) === entry) carried.delete(target);
            });
      };
      documents.set(uri.toString(), model);
      opening.set(document, [
        ...(unread ? [{ operation: "restore-edits" as const, error: unread.error }] : []),
        // The view of the old path, which was told of it, is gone.
        ...(moved && entry?.failure ? [{ operation: "save-before-rename" as const, error: entry.failure.error }] : []),
      ]);
      offerCommands();
      return document;
    },
    resolveCustomEditor: async (document, panel) => {
      const model = documents.get(document.uri.toString())!;
      await host.resolveEditor(model, panel);
      for (const { operation, error } of opening.get(document) ?? []) tellFailure(operation, error, model);
      opening.delete(document);
      // VS Code does not know of the unsaved edits that a renamed document opens with.
      compareLater(document);
    },
    saveCustomDocument: async (document, token) => {
      if (agreeing.delete(document)) {
        // The edits made since then are not for this save.
        if (document.isDirty) throw new vscode.CancellationError();
        return;
      }
      const model = documents.get(document.uri.toString())!;
      try {
        await host.settle(model);
        await document.save(token);
      } catch (error) {
        refused.add(document);
        if (error instanceof FileConflictError) {
          askAboutConflict(model);
          await tellHidden(model);
        } else if (!token.isCancellationRequested) {
          tellFailure("save", error, model);
        }
        // VS Code keeps the document unsaved, as after any failure, and shows no message of its own for this error.
        throw new vscode.CancellationError();
      }
      host.postFileState(model);
    },
    saveCustomDocumentAs: async (document, target, token) => {
      const model = documents.get(document.uri.toString())!;
      try {
        await host.settle(model);
        await document.saveAs(target, token);
      } catch (error) {
        if (!token.isCancellationRequested) tellFailure("save-as", error, model);
        throw new vscode.CancellationError();
      }
    },
    revertCustomDocument: async (document) => {
      reverting.add(document);
      try {
        await document.revert();
      } catch (error) {
        // VS Code shows the document as saved whether the revert worked or not.
        tellFailure("revert", error, documents.get(document.uri.toString()));
        throw error;
      } finally {
        reverting.delete(document);
        compareLater(document);
      }
      const model = documents.get(document.uri.toString());
      if (model) host.postFileState(model);
    },
    backupCustomDocument: async (document, backupContext, token) => {
      // A backup without the last input of a view that does not answer is better than none.
      await host.settle(documents.get(document.uri.toString())!).catch(() => {});
      backedUp.add(document);
      return document.backup(backupContext.destination, token);
    },
  };

  return [
    changes,
    vscode.window.registerCustomEditorProvider(SLIDE_EDITOR, provider, {
      webviewOptions: { retainContextWhenHidden: true },
      supportsMultipleEditorsPerDocument: true,
    }),
    vscode.window.tabGroups.onDidChangeTabs(({ opened, changed }) => {
      for (const { input } of [...opened, ...changed]) {
        const model = isSlideTab(input) ? documents.get(input.uri.toString()) : undefined;
        if (model) compareLater(model.document);
      }
    }),
    // VS Code opens a renamed document again at its new path, from its file, and drops the undo stack and the unsaved
    // edits of the document. So the documents that a rename of a file or of a folder moves are saved first.
    vscode.workspace.onWillRenameFiles((event) => {
      event.waitUntil(
        (async () => {
          for (const { oldUri, newUri } of event.files) {
            const source = oldUri.toString();
            for (const [key, model] of [...documents]) {
              if (key !== source && !key.startsWith(`${source}/`)) continue;
              const document = model.document;
              let unsaved: { error: unknown } | undefined;
              try {
                // A view that does not answer keeps its last input.
                await host.settle(model).catch(() => {});
                // VS Code returns to its save point by itself before it moves the file.
                if (document.isDirty) await document.save();
                host.postFileState(model);
              } catch (error) {
                // The document at the new path has the conflict too, and its view tells of it.
                if (!(error instanceof FileConflictError)) {
                  unsaved = { error };
                  tellFailure("save-before-rename", error, model);
                }
              }
              // Edits that could not be saved open with the document at its new path.
              for (const [target, entry] of carried) if (entry.source === document) carried.delete(target);
              if (document.isDirty)
                carried.set(newUri.toString() + key.slice(source.length), {
                  unsaved: document.unsaved(),
                  source: document,
                  failure: unsaved,
                });
            }
          }
        })(),
      );
    }),
  ];
}

/**
 * Look at the file of a document when it changes on disk. VS Code does not watch the file of a custom document. Changes
 * on disk, such as from Git, appear while the document has no unsaved edits, and else the view tells of them.
 */
function watchFile(model: OpenDocument, host: SlideEditorHost): { changed(): void; dispose(): void } {
  const document = model.document;
  const uri = document.uri;
  const inWorkspace = uri.scheme === "file" && vscode.workspace.getWorkspaceFolder(uri) !== undefined;
  const watcher = vscode.workspace.createFileSystemWatcher(
    new vscode.RelativePattern(vscode.Uri.joinPath(uri, ".."), watchPattern(inWorkspace)),
  );
  // The error of a failed read is shown once until the file changes again.
  let reported = false;
  const finished = () => reloads.set(document, (reloads.get(document) ?? 0) + 1);
  const reader = new FileChangeReader(
    async () => {
      // When the file differs from the saved version, edits still in the view reach the document first, so that they
      // count as unsaved. During IME composition, and when the view does not answer, the file is read later.
      const outcome = await document.reload(() => host.idle(model).catch(() => false));
      if (outcome === "later") return false;
      host.postFileState(model);
      if (outcome === "read") tellFileRead(model);
      finished();
      return true;
    },
    (error) => {
      if (!reported) tellFailure("read-file", error, model);
      reported = true;
      finished();
    },
  );
  const changed = () => {
    reported = false;
    reader.changed();
  };
  const onFile = (file: vscode.Uri) => {
    if (file.toString() === uri.toString()) changed();
  };
  watcher.onDidChange(onFile);
  watcher.onDidCreate(onFile);
  // A deleted file has nothing that a save could write over.
  watcher.onDidDelete(onFile);
  return {
    changed,
    dispose: () => {
      reader.dispose();
      watcher.dispose();
    },
  };
}
