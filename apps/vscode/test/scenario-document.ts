import { addSlide, createDeck, type Deck, Editor, migrateDeck } from "@ptica/extension-office/model";
import * as vscode from "vscode";
import { loadDocument, officeSdk } from "../../../tests/fixtures/office-sdk.ts";
import type { PticaTestApi } from "../src/extension.ts";
import { until } from "./wait.ts";

/** The functions the extension returns in the test mode of extensions. */
export async function testApi(): Promise<PticaTestApi> {
  const api = (await vscode.extensions.getExtension("ptica.ptica-vscode")!.activate()) as PticaTestApi | undefined;
  if (!api) throw new Error("The extension did not run in the test mode.");
  return api;
}

/** A copy of the version that the extension gives as the JSON text of its stored form. */
export const parseDeck = (text: string): Deck =>
  officeSdk.drawingDocument(officeSdk.storeDocument(migrateDeck(JSON.parse(text)), { validate: false }));

/** A slide document open in the editor. The extension holds its versions, so the scenarios read and replace them through it. */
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
  /** The current version as the JSON text of its stored form, without images. */
  getText(): string {
    return this.#state().text;
  }
  /** A copy of the current version. */
  get deck(): Deck {
    return parseDeck(this.getText());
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
    await until(() => this.reloads > after, `The file was not read again: ${this.uri.toString()}`);
  }
  async save(): Promise<boolean> {
    return Boolean(await vscode.workspace.save(this.uri));
  }
  /** Replace the content with one edit that undo reverses. Its images must be in the document already. */
  replace(deck: Deck): void {
    this.#api.replaceDocument(this.uri, deck);
  }
}

/** Write a .ptica document with the content of a new standard document and open it. */
export async function createDocument(uri: vscode.Uri): Promise<void> {
  const editor = new Editor(createDeck());
  editor.transact({ operations: addSlide(editor.deck, "slide-1") });
  await vscode.workspace.fs.createDirectory(vscode.Uri.joinPath(uri, ".."));
  await vscode.workspace.fs.writeFile(uri, officeSdk.saveDocument(editor.deck, {}));
  await openDocument(uri);
}

/** Open a .ptica document in the slide editor, and wait until the extension has read it. */
export async function openDocument(uri: vscode.Uri, column?: vscode.ViewColumn): Promise<void> {
  const api = await testApi();
  await vscode.commands.executeCommand("vscode.openWith", uri, "ptica.archive", column);
  await until(() => api.document(uri), `The extension opens the document: ${uri.toString()}`);
}

/**
 * The document in the file. VS Code empties a file before it writes it, so a read during a save finds a part of it. The
 * read is then repeated, and fails when the file stays unreadable.
 */
export async function savedDocument(uri: vscode.Uri): Promise<ReturnType<typeof loadDocument>> {
  let saved: ReturnType<typeof loadDocument> | undefined;
  let problem: unknown;
  await until(
    async () => {
      const bytes = await vscode.workspace.fs.readFile(uri);
      try {
        saved = loadDocument(bytes);
      } catch (error) {
        problem = error;
      }
      return saved;
    },
    () => `The file is a whole document: ${uri.fsPath}: ${problem}`,
  );
  return saved!;
}
