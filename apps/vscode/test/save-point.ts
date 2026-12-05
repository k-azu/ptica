import assert from "node:assert/strict";
import * as vscode from "vscode";
import { createDocument, ScenarioDocument, testApi } from "./scenario-document.ts";

/**
 * VS Code decides from its own undo stack whether a document has unsaved edits. It keeps the position of its save point
 * when an edit drops the edits after the current one, so a later edit at that position made VS Code show a document with
 * unsaved edits as saved. It shows a document as saved after a revert that failed too.
 */
export async function checkSavePoint(root: vscode.Uri): Promise<void> {
  const api = await testApi();
  const uri = vscode.Uri.joinPath(root, "save-point", "deck.ptica");
  await createDocument(uri);
  for (let i = 0; i < 100 && !api.document(uri); i++) await new Promise((resolve) => setTimeout(resolve, 100));
  const doc = new ScenarioDocument(api, uri);
  const tab = () =>
    vscode.window.tabGroups.all
      .flatMap((group) => group.tabs)
      .find(
        ({ input }) =>
          input instanceof vscode.TabInputCustom && input.viewType === "ptica.archive" && input.uri.toString() === uri.toString(),
      );
  const waitForTab = async (dirty: boolean) => {
    for (let i = 0; i < 100 && tab()?.isDirty !== dirty; i++) await new Promise((resolve) => setTimeout(resolve, 20));
    return tab()?.isDirty;
  };
  // VS Code takes the edits that the extension reports a moment later, and the extension compares its state with the tab
  // a moment after that.
  const settle = (ms = 700) => new Promise((resolve) => setTimeout(resolve, ms));
  const notes = () => doc.deck.slides[0]!.notes;
  const edit = async (text: string) => {
    const deck = doc.deck;
    deck.slides[0]!.notes = text;
    doc.replace(deck);
    await settle();
  };
  await edit("A");
  await edit("B");
  assert.ok(await doc.save());
  assert.equal(await waitForTab(false), false);
  // Undo to the saved version and redo keep the document and VS Code in step.
  await vscode.commands.executeCommand("undo");
  await settle();
  assert.equal(notes(), "A");
  assert.equal(tab()?.isDirty, true);
  await vscode.commands.executeCommand("redo");
  await settle();
  assert.equal(doc.isDirty, false);
  assert.equal(tab()?.isDirty, false, "VS Code shows the saved version as saved after undo and redo");
  await vscode.commands.executeCommand("undo");
  await vscode.commands.executeCommand("undo");
  assert.equal(notes(), "");
  await edit("C");
  await edit("D");
  // D is at the position of the save point that VS Code kept.
  assert.equal(tab()?.isDirty, true, "VS Code shows a document with unsaved edits as unsaved");
  assert.ok(doc.isDirty);

  // A file that cannot be read makes the revert fail, and the edits stay unsaved.
  const saved = await vscode.workspace.fs.readFile(uri);
  const errors = api.errors().length;
  await vscode.workspace.fs.writeFile(uri, new TextEncoder().encode("{"));
  await vscode.commands.executeCommand("workbench.action.files.revert");
  await settle(1000);
  assert.equal(notes(), "D");
  assert.match(api.errors().slice(errors).join("\n"), /Cannot revert deck\.ptica/);
  assert.equal(await waitForTab(true), true, "VS Code keeps a document unsaved when its revert fails");
  await vscode.workspace.fs.writeFile(uri, saved);
  await vscode.commands.executeCommand("workbench.action.files.revert");
  // VS Code shows the document as saved before the extension has read the file.
  for (let i = 0; i < 100 && notes() !== "B"; i++) await settle(20);
  assert.equal(notes(), "B");
  await settle();
  assert.equal(doc.isDirty, false);
  assert.equal(tab()?.isDirty, false, "VS Code shows a reverted document as saved");
  // VS Code returns to the position of its save point and keeps the edits before it. Undo returns to the version of
  // such an edit, and an edit brings VS Code back to the position of its save point.
  await vscode.commands.executeCommand("undo");
  await settle();
  assert.equal(notes(), "C");
  assert.ok(doc.isDirty);
  assert.equal(tab()?.isDirty, true);
  await edit("F");
  assert.equal(tab()?.isDirty, true, "VS Code shows an edit after a revert to a dropped save point as unsaved");
  assert.ok(await doc.save());
  assert.equal(await waitForTab(false), false);
  assert.equal(doc.isDirty, false);

  // Another custom editor can show the same file in a tab of its own, here the Markdown preview in the first group. The
  // extension once took the state of that tab for the state of the slides, which then stayed unsaved after an undo.
  await vscode.commands.executeCommand("workbench.action.closeAllEditors");
  await vscode.commands.executeCommand("vscode.openWith", uri, "vscode.markdown.preview.editor", vscode.ViewColumn.One);
  await vscode.commands.executeCommand("vscode.openWith", uri, "ptica.archive", vscode.ViewColumn.Two);
  for (let i = 0; i < 100 && !api.document(uri); i++) await settle(100);
  const preview = () =>
    vscode.window.tabGroups.all
      .flatMap((group) => group.tabs)
      .find(({ input }) => input instanceof vscode.TabInputCustom && input.viewType === "vscode.markdown.preview.editor");
  assert.ok(preview() && tab(), "the file is open in the preview and in the slide editor");
  await edit("G");
  assert.equal(tab()?.isDirty, true);
  await vscode.commands.executeCommand("undo");
  await settle();
  assert.equal(doc.isDirty, false);
  assert.equal(tab()?.isDirty, false, "the slides show as saved after an undo while another editor has the file");
  assert.ok(await vscode.window.tabGroups.close(preview()!));
  await vscode.commands.executeCommand("workbench.action.editorLayoutSingle");
  await vscode.commands.executeCommand("vscode.openWith", uri, "ptica.archive");

  // Closing a document without saving reverts it, and VS Code closes its editor without waiting. A file that is gone
  // then shows no error for the closed document.
  await edit("H");
  await vscode.workspace.fs.delete(uri);
  await vscode.commands.executeCommand("vscode.openWith", uri, "ptica.archive");
  const shown = api.errors().length;
  await vscode.commands.executeCommand("workbench.action.revertAndCloseActiveEditor");
  await settle(1000);
  assert.equal(tab(), undefined);
  assert.deepEqual(
    api
      .errors()
      .slice(shown)
      .filter((message) => message.startsWith("Cannot revert")),
    [],
    "closing a document without saving shows no error when its file is gone",
  );
  await vscode.commands.executeCommand("workbench.action.closeAllEditors");
  console.log("VS Code: a document stays unsaved at the position of a dropped save point and after a failed revert");
}
