import { addSlide, createDeck, Editor } from "@ptica/extension-office/model";
import * as vscode from "vscode";
import type { PticaTestApi } from "../src/extension.ts";
import { decodeProject, encodeProject } from "../src/project.ts";

/** The functions the extension returns in the test mode of extensions. */
export async function testApi(): Promise<PticaTestApi> {
  const api = (await vscode.extensions.getExtension("ptica.ptica-vscode")!.activate()) as PticaTestApi | undefined;
  if (!api) throw new Error("The extension did not run in the test mode.");
  return api;
}

/**
 * A slide document open in the editor, read as the JSON text of a .ptica.json file without images. A .ptica and a
 * .ptica.json document hold their versions in the extension, so the scenarios read and replace them through it.
 */
export class ScenarioDocument {
  readonly uri: vscode.Uri;
  readonly #api: PticaTestApi;
  constructor(api: PticaTestApi, uri: vscode.Uri) {
    this.#api = api;
    this.uri = uri;
  }
  #state() {
    const state = this.#api.document(this.uri);
    if (!state) throw new Error(`The document is not open: ${this.uri.toString()}`);
    return state;
  }
  getText(): string {
    return this.#state().text;
  }
  get isDirty(): boolean {
    return this.#state().dirty;
  }
  /** How many times the extension has finished reading the file again after a change on disk. */
  get reloads(): number {
    return this.#state().reloads;
  }
  /** Wait until the extension finishes reading the file again after the given count. */
  async reloaded(after: number): Promise<void> {
    for (let i = 0; i < 100 && this.reloads <= after; i++) await new Promise((resolve) => setTimeout(resolve, 100));
    if (this.reloads <= after) throw new Error(`The file was not read again: ${this.uri.toString()}`);
  }
  async save(): Promise<boolean> {
    return Boolean(await vscode.workspace.save(this.uri));
  }
  /** Replace the content with one edit that undo reverses, as the JSON text of the document. */
  replace(text: string): void {
    this.#api.replaceDocument(this.uri, decodeProject(text));
  }
}

/**
 * Write a .ptica.json document with the content of a new standard document and open it. The extension creates only
 * .ptica documents, and opens .ptica.json documents made by older versions.
 */
export async function createJsonDocument(uri: vscode.Uri): Promise<void> {
  if (!uri.path.endsWith(".ptica.json")) throw new Error(`Not a .ptica.json path: ${uri.toString()}`);
  const editor = new Editor(createDeck());
  editor.transact({ operations: addSlide(editor.deck, "slide-1") });
  await vscode.workspace.fs.createDirectory(vscode.Uri.joinPath(uri, ".."));
  await vscode.workspace.fs.writeFile(uri, new TextEncoder().encode(encodeProject(editor.deck)));
  await vscode.commands.executeCommand("vscode.openWith", uri, "ptica.editor");
}
