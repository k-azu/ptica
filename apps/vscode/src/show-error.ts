import * as vscode from "vscode";

/** The errors shown, once the integration tests collect them. */
let shownErrors: string[] | undefined;
/** Collect the errors shown from now on, for the integration tests. */
export function collectErrors(): () => string[] {
  shownErrors = [];
  return () => [...(shownErrors ?? [])];
}
export function showError(error: unknown): void {
  // Only the message is shown to users, without the name of the error type such as "Error:".
  const message = error instanceof Error ? error.message : String(error);
  shownErrors?.push(message);
  void vscode.window.showErrorMessage(message);
}
