import type * as vscode from "vscode";

// What a person chose for the view, which VS Code keeps: the panels that are open for all documents, and for each file
// where the person was in it. A webview has a storage of its own that ends with its tab.

export type ViewChoices = Record<string, string>;

const GENERAL = "viewChoices";
const FILE = "viewChoices:";
const fileKey = (uri: vscode.Uri) => FILE + uri.toString();

let states: Pick<vscode.ExtensionContext, "globalState" | "workspaceState">;
export function keepViewChoicesIn(context: typeof states): void {
  states = context;
}

export const generalChoices = (): ViewChoices => states.globalState.get(GENERAL, {});
export const fileChoices = (uri: vscode.Uri): ViewChoices => states.workspaceState.get(fileKey(uri), {});

export const keepGeneralChoice = (key: string, value: string) => states.globalState.update(GENERAL, { ...generalChoices(), [key]: value });
export const keepFileChoice = (uri: vscode.Uri, key: string, value: string) =>
  states.workspaceState.update(fileKey(uri), { ...fileChoices(uri), [key]: value });

/** Gives a file, or the files of a folder, the choices of where they come from, for a rename and for Save As. */
export async function copyFileChoices(from: vscode.Uri, to: vscode.Uri): Promise<void> {
  for (const key of keysUnder(from))
    await states.workspaceState.update(fileKey(to) + key.slice(fileKey(from).length), states.workspaceState.get(key));
}
export async function dropFileChoices(uri: vscode.Uri): Promise<void> {
  for (const key of keysUnder(uri)) await states.workspaceState.update(key, undefined);
}
const keysUnder = (uri: vscode.Uri) =>
  states.workspaceState.keys().filter((key) => key === fileKey(uri) || key.startsWith(`${fileKey(uri)}/`));

/** Which panels the person keeps open, for the frame that shows before the editor reads the choices itself. */
export function openPanels(uri: vscode.Uri): { slides: boolean; panel: boolean } {
  const kept = fileChoices(uri)["ptica.panels"] ?? generalChoices()["ptica.panels"];
  const { slides, panel } = JSON.parse(kept ?? "{}") as { slides?: boolean; panel?: boolean };
  return { slides: slides !== false, panel: panel !== false };
}
