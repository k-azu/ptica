import assert from "node:assert/strict";
import * as vscode from "vscode";
import { decodeProject, encodeProject } from "../src/project.ts";
import { createJsonDocument, ScenarioDocument, testApi } from "./scenario-document.ts";

/**
 * VS Code keeps the position of its save point when an edit drops the edits after the current one, so a later edit at
 * that position made VS Code show a document with unsaved edits as saved. A revert that fails keeps the document unsaved
 * too. A renamed document whose file is also open in a text editor when its tab is shown gets no save point, so it stays
 * unsaved until a save.
 */
export async function checkSavePoint(root: vscode.Uri): Promise<void> {
  const api = await testApi();
  const uri = vscode.Uri.joinPath(root, "save-point", "deck.ptica.json");
  await createJsonDocument(uri);
  for (let i = 0; i < 100 && !api.document(uri); i++) await new Promise((resolve) => setTimeout(resolve, 100));
  let doc = new ScenarioDocument(api, uri);
  const tab = (target = doc.uri) =>
    vscode.window.tabGroups.all
      .flatMap((group) => group.tabs)
      .find(({ input }) => input instanceof vscode.TabInputCustom && input.uri.toString() === target.toString());
  const waitForTab = async (dirty: boolean) => {
    for (let i = 0; i < 100 && tab()?.isDirty !== dirty; i++) await new Promise((resolve) => setTimeout(resolve, 20));
    return tab()?.isDirty;
  };
  // VS Code takes the edits that the extension reports a moment later, and the tab shows the state before until then.
  const settle = (ms = 500) => new Promise((resolve) => setTimeout(resolve, ms));
  const edit = async (notes: string) => {
    const deck = decodeProject(doc.getText());
    deck.slides[0]!.notes = notes;
    doc.replace(encodeProject(deck));
    await settle();
  };
  await edit("A");
  await edit("B");
  assert.ok(await doc.save());
  await vscode.commands.executeCommand("undo");
  await vscode.commands.executeCommand("undo");
  assert.equal(decodeProject(doc.getText()).slides[0]!.notes, "");
  await edit("C");
  await edit("D");
  // D is at the position of the save point that VS Code kept.
  assert.equal(tab()?.isDirty, true, "VS Code shows a document with unsaved edits as unsaved");
  assert.ok(doc.isDirty);

  // A file that cannot be read makes the revert fail, and the edits stay unsaved.
  const saved = await vscode.workspace.fs.readFile(uri);
  await vscode.workspace.fs.writeFile(uri, new TextEncoder().encode("{"));
  await vscode.commands.executeCommand("workbench.action.files.revert");
  await new Promise((resolve) => setTimeout(resolve, 1000));
  assert.equal(decodeProject(doc.getText()).slides[0]!.notes, "D");
  assert.equal(await waitForTab(true), true, "VS Code keeps a document unsaved when its revert fails");
  await vscode.workspace.fs.writeFile(uri, saved);
  await vscode.commands.executeCommand("workbench.action.files.revert");
  assert.equal(await waitForTab(false), false);
  const notes = () => decodeProject(doc.getText()).slides[0]!.notes;
  // VS Code shows the document as saved before the extension has read the file.
  for (let i = 0; i < 100 && notes() !== "B"; i++) await settle(20);
  assert.equal(notes(), "B");
  // VS Code returns to the position of its save point and keeps the edits before it, which no longer change the
  // document. An undo of one of them and an edit bring VS Code back to that position.
  await vscode.commands.executeCommand("undo");
  await settle();
  assert.equal(notes(), "B");
  await edit("F");
  assert.equal(tab()?.isDirty, true, "VS Code shows an edit after a revert to a dropped save point as unsaved");
  await vscode.commands.executeCommand("workbench.action.files.revert");
  for (let i = 0; i < 100 && notes() !== "B"; i++) await settle(20);
  assert.equal(await waitForTab(false), false);

  // A renamed document without unsaved edits opens when its tab is shown, here behind a text editor of another file.
  await edit("E");
  assert.ok(await doc.save());
  assert.equal(doc.isDirty, false);
  const front = vscode.Uri.joinPath(uri, "..", "front.txt");
  await vscode.workspace.fs.writeFile(front, new TextEncoder().encode("in front"));
  await vscode.window.showTextDocument(front, { preview: false });
  const renamed = vscode.Uri.joinPath(uri, "..", "renamed.ptica.json");
  const rename = new vscode.WorkspaceEdit();
  rename.renameFile(uri, renamed);
  assert.ok(await vscode.workspace.applyEdit(rename));
  await settle(1000);
  await vscode.window.showTextDocument(renamed, { viewColumn: vscode.ViewColumn.Beside, preview: false });
  await vscode.commands.executeCommand("vscode.openWith", renamed, "ptica.editor", vscode.ViewColumn.One);
  for (let i = 0; i < 100 && !api.document(renamed); i++) await settle(100);
  doc = new ScenarioDocument(api, renamed);
  await settle(1000);
  assert.equal(notes(), "E");
  await vscode.commands.executeCommand("undo");
  await settle();
  assert.equal(notes(), "B");
  assert.ok(doc.isDirty);
  assert.equal(tab()?.isDirty, true, "VS Code shows a renamed document unsaved before its saved version while a text editor has its file");
  await vscode.commands.executeCommand("workbench.action.files.revert");
  for (let i = 0; i < 100 && notes() !== "E"; i++) await settle(20);
  assert.equal(await waitForTab(false), false);

  // The view asks VS Code to undo while a text editor beside it is active, and VS Code runs undo on the active editor.
  await edit("G");
  const beside = await vscode.window.showTextDocument(front, { viewColumn: vscode.ViewColumn.Beside, preview: false });
  assert.ok(await beside.edit((builder) => builder.insert(new vscode.Position(0, 0), "typed ")));
  assert.equal(await api.viewRequest(doc.uri, "undo"), true);
  for (let i = 0; i < 100 && notes() !== "E"; i++) await settle(20);
  assert.equal(notes(), "E", "the view's undo changes the slides");
  assert.equal(beside.document.getText(), "typed in front", "the view's undo leaves the editor beside the slides alone");
  await vscode.window.showTextDocument(beside.document);
  await vscode.commands.executeCommand("workbench.action.files.revert");

  // Closing a document without saving reverts it, and VS Code closes its editor without waiting. A file that cannot be
  // read then shows no error for the closed document.
  await edit("H");
  await vscode.workspace.fs.delete(doc.uri);
  await vscode.commands.executeCommand("vscode.openWith", doc.uri, "ptica.editor");
  const errors = api.errors().length;
  await vscode.commands.executeCommand("workbench.action.revertAndCloseActiveEditor");
  await settle(1000);
  assert.equal(tab(), undefined);
  assert.deepEqual(
    api
      .errors()
      .slice(errors)
      .filter((message) => message.startsWith("Cannot revert")),
    [],
    "closing a document without saving shows no error when its file is gone",
  );
  await vscode.commands.executeCommand("workbench.action.closeAllEditors");
  console.log("VS Code: a document stays unsaved at the position of a dropped save point and after a failed revert");
}
