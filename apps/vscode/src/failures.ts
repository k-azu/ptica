import * as vscode from "vscode";
import { documents, type OpenDocument, post, viewInUse } from "./open-documents.ts";
import { type FailedOperation, replyError } from "./protocol.ts";

// What a person learns of an operation of the extension that failed. The editor that they look at tells of it in a notice,
// with the sentences of the view. VS Code tells of it when no editor can. The reason goes to the log in both cases.

/** Where the reasons go that a person does not read: codes, English messages and paths. */
export const log = vscode.window.createOutputChannel("Ptica", { log: true });

const FAILED: Record<FailedOperation, (name: string) => string> = {
  save: (name) => vscode.l10n.t("Cannot save {0}.", name),
  "save-as": (name) => vscode.l10n.t("Cannot save {0} under another name.", name),
  "save-before-rename": (name) => vscode.l10n.t("Cannot save {0} before the rename. Its edits stay unsaved.", name),
  revert: (name) => vscode.l10n.t("Cannot revert {0}.", name),
  "read-file": (name) => vscode.l10n.t("Cannot read the changed file {0}.", name),
  "restore-edits": (name) => vscode.l10n.t("Cannot restore the unsaved edits of {0}. The editor shows the file.", name),
  "export-pptx": (name) => vscode.l10n.t("Cannot export {0} as PPTX.", name),
  export: (name) => vscode.l10n.t("Cannot export {0}.", name),
  open: () => vscode.l10n.t("Cannot open the slide document."),
  create: () => vscode.l10n.t("Cannot create the slide document."),
  "create-project": () => vscode.l10n.t("Cannot create the slide project."),
  "import-pptx": () => vscode.l10n.t("Cannot import the PPTX file."),
  "set-up-ai": () => vscode.l10n.t("Cannot set up the AI integration."),
  "connect-ai": () => vscode.l10n.t("The AI integration is not available. Editing slides works without it."),
  message: () => vscode.l10n.t("Cannot take a message of the slide editor. Open the document again."),
};

/** What to do next, by the code of the error. The view has the same codes in HOST_ADVICE. */
export const ADVICE: Readonly<Record<string, () => string>> = {
  "document-changed": () => vscode.l10n.t("The document changed meanwhile. Try again."),
  "document-exists": () => vscode.l10n.t("A file with this name exists. Choose another name."),
  "document-is-open": () => vscode.l10n.t("The document is open in the slide editor. Close it, or import into another file."),
  "invalid-input": () => vscode.l10n.t("Choose a name that ends in .ptica in the folder of the project."),
  "invalid-mcp-config": () => vscode.l10n.t("Correct the JSON in .mcp.json."),
  "limit-exceeded": () => vscode.l10n.t("The file is too large. Use fewer slides or images."),
  "no-active-document": () => vscode.l10n.t("Open the slide document first."),
  "no-project": () => vscode.l10n.t("Open the folder of the project first."),
  "not-powerpoint": () => vscode.l10n.t("The file is damaged or not a PowerPoint presentation. Save it again in PowerPoint."),
  EACCES: () => vscode.l10n.t("Check the permissions of the file."),
  EBUSY: () => vscode.l10n.t("Close the file in the other application."),
  ENOSPC: () => vscode.l10n.t("Free some space on the disk."),
  EROFS: () => vscode.l10n.t("The file is in a read-only place. Choose another place."),
  FileNotFound: () => vscode.l10n.t("The file does not exist."),
  NoPermissions: () => vscode.l10n.t("Check the permissions of the file."),
  Unavailable: () => vscode.l10n.t("Check the connection to the place of the file."),
};

let told: string[] | undefined;
/** Collects what fails from now on with its reason, for the integration tests. */
export function collectFailures(): () => string[] {
  told = [];
  return () => [...(told ?? [])];
}

const nameOf = ({ document }: OpenDocument) => document.uri.path.split("/").pop()!;

/** Tells the person of an operation that failed, for a document or for a command that has none. */
export function tellFailure(operation: FailedOperation, error: unknown, model?: OpenDocument): void {
  const failure = replyError(error);
  const what = FAILED[operation](model ? nameOf(model) : "");
  told?.push(`${what} ${failure.error}`);
  // The editor in front takes what has no document, such as an import that starts while a document is open.
  const view = model ? viewInUse(model) : [...documents.values()].flatMap(({ views }) => [...views]).find(({ panel }) => panel.active);
  if (view?.panel.visible) {
    const { error: message = "", code } = failure;
    void view.ready.promise.then(() => post(view, { kind: "failure", operation, message, ...(code !== undefined && { code }) }));
    return;
  }
  log.error(`${what} ${failure.error}${failure.code ? ` [${failure.code}]` : ""}`);
  const advice = failure.code !== undefined && Object.hasOwn(ADVICE, failure.code) ? ADVICE[failure.code]!() : undefined;
  const show = vscode.l10n.t("Show Document");
  const open = vscode.l10n.t("Show Log");
  void vscode.window
    .showErrorMessage([what, advice].filter(Boolean).join(" "), ...(model ? [show] : []), ...(advice ? [] : [open]))
    .then((choice) => {
      if (choice === show) view?.panel.reveal();
      else if (choice === open) log.show(true);
    });
}
