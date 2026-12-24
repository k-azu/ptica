import * as vscode from "vscode";
import { documents, type OpenDocument, post } from "./open-documents.ts";
import { type FailedOperation, replyError } from "./protocol.ts";

// What a person learns of an operation of the extension that failed. The editor that they look at tells of it in a notice,
// with the sentences of the view. VS Code tells of it when no editor can. The reason goes to the log in both cases.

/** Where the reasons go that a person does not read: codes, English messages and paths. */
export const log = vscode.window.createOutputChannel("Ptica", { log: true });

const FAILED: Record<FailedOperation, (name: string) => string> = {
  save: (name) => `Cannot save ${name}.`,
  "save-as": (name) => `Cannot save ${name} under another name.`,
  "save-before-rename": (name) => `Cannot save ${name} before the rename. Its edits stay unsaved.`,
  revert: (name) => `Cannot revert ${name}.`,
  "read-file": (name) => `Cannot read the changed file ${name}.`,
  "restore-edits": (name) => `Cannot restore the unsaved edits of ${name}. The editor shows the file.`,
  "export-pptx": (name) => `Cannot export ${name} as PPTX.`,
  export: (name) => `Cannot export ${name}.`,
  open: () => "Cannot open the slide document.",
  create: () => "Cannot create the slide document.",
  "create-project": () => "Cannot create the slide project.",
  "import-pptx": () => "Cannot import the PPTX file.",
  "set-up-ai": () => "Cannot set up the AI integration.",
  "connect-ai": () => "The AI integration is not available. Editing slides works without it.",
  message: () => "Cannot take a message of the slide editor. Open the document again.",
};

/** What to do next, by the code of the error. The view has the same codes in HOST_ADVICE. */
export const ADVICE: Readonly<Record<string, () => string>> = {
  "document-changed": () => "The document changed meanwhile. Try again.",
  "document-exists": () => "A file with this name exists. Choose another name.",
  "document-is-open": () => "The document is open in the slide editor. Close it, or import into another file.",
  "invalid-input": () => "Choose a name that ends in .ptica in the folder of the project.",
  "invalid-mcp-config": () => "Correct the JSON in .mcp.json.",
  "limit-exceeded": () => "The file is too large. Use fewer slides or images.",
  "no-active-document": () => "Open the slide document first.",
  "no-project": () => "Open the folder of the project first.",
  "not-powerpoint": () => "The file is damaged or not a PowerPoint presentation. Save it again in PowerPoint.",
  EACCES: () => "Check the permissions of the file.",
  EBUSY: () => "Close the file in the other application.",
  ENOSPC: () => "Free some space on the disk.",
  EROFS: () => "The file is in a read-only place. Choose another place.",
  FileNotFound: () => "The file does not exist.",
  NoPermissions: () => "Check the permissions of the file.",
  Unavailable: () => "Check the connection to the place of the file.",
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
  const panel = model
    ? [...model.panels].filter(({ visible }) => visible).sort((a, b) => Number(b.active) - Number(a.active))[0]
    : [...documents.values()].flatMap(({ panels }) => [...panels]).find(({ active, visible }) => active && visible);
  if (panel) {
    const { error: message = "", code } = failure;
    const owner = model ?? [...documents.values()].find(({ panels }) => panels.has(panel));
    void (owner?.ready.get(panel)?.promise ?? Promise.resolve()).then(() =>
      post(panel, { kind: "failure", operation, message, ...(code !== undefined && { code }) }),
    );
    return;
  }
  log.error(`${what} ${failure.error}${failure.code ? ` [${failure.code}]` : ""}`);
  const advice = failure.code !== undefined && Object.hasOwn(ADVICE, failure.code) ? ADVICE[failure.code]!() : undefined;
  const show = "Show Document";
  const open = "Show Log";
  void vscode.window
    .showErrorMessage([what, advice].filter(Boolean).join(" "), ...(model ? [show] : []), ...(advice ? [] : [open]))
    .then((choice) => {
      if (choice === show) [...(model?.panels ?? [])][0]?.reveal();
      else if (choice === open) log.show(true);
    });
}
