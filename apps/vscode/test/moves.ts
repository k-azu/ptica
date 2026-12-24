import assert from "node:assert/strict";
import { chmod } from "node:fs/promises";
import { createEmptyDeck, createFrame, createImage, createSlide } from "@ptica/extension-office/model";
import type { Browser } from "playwright";
import * as vscode from "vscode";
import { images as sampleImages } from "../../../packages/ooxml/examples/sample-deck.ts";
import { loadDocument, officeSdk } from "../../../tests/fixtures/office-sdk.ts";
import { ScenarioDocument, testApi } from "./scenario-document.ts";
import { editorFrame, until, untilEqual } from "./wait.ts";

/**
 * VS Code opens a renamed document again from its file, without its undo stack and its unsaved edits. So a rename of a
 * document, or of a folder that holds it, saves the document first. Edits that cannot be saved, here because the file
 * changed on disk, stay unsaved in the document at the new path, whose view tells of the change. When the rename fails too, they stay with the document
 * at its path, and do not show in a file that appears at the new path later.
 */
export async function checkMoves(root: vscode.Uri, browser: Browser): Promise<void> {
  const api = await testApi();
  const png = sampleImages.gradient!;
  const open = async (uri: vscode.Uri) => {
    await until(() => api.document(uri), `The extension opens ${uri.path}`);
    return new ScenarioDocument(api, uri);
  };
  const tabDirty = (uri: vscode.Uri) =>
    vscode.window.tabGroups.all
      .flatMap((group) => group.tabs)
      .find(({ input }) => input instanceof vscode.TabInputCustom && input.uri.toString() === uri.toString())?.isDirty;
  const edit = (doc: ScenarioDocument, notes: string) => {
    const deck = doc.deck;
    deck.slides[0]!.notes = notes;
    doc.replace(deck);
  };
  const rename = async (from: vscode.Uri, to: vscode.Uri) => {
    const move = new vscode.WorkspaceEdit();
    move.renameFile(from, to);
    assert.ok(await vscode.workspace.applyEdit(move));
  };
  const onDisk = async (uri: vscode.Uri) => loadDocument(await vscode.workspace.fs.readFile(uri));
  const notes = (doc: ScenarioDocument) => doc.deck.slides[0]!.notes;

  const folder = vscode.Uri.joinPath(root, "move");
  const uri = vscode.Uri.joinPath(folder, "資料.ptica");
  const deck = createEmptyDeck();
  deck.assets.push({ id: "photo", kind: "image", uri: "asset:photo", mimeType: "image/png", pixelWidth: 64, pixelHeight: 64 });
  deck.slides.push(createSlide("slide-1", [createImage("picture", "photo", createFrame(0, 0, 1000000, 1000000))]));
  await vscode.workspace.fs.createDirectory(folder);
  await vscode.workspace.fs.writeFile(uri, officeSdk.saveDocument(deck, { photo: png }));
  await vscode.commands.executeCommand("vscode.openWith", uri, "ptica.archive");
  const doc = await open(uri);
  edit(doc, "Unsaved before the folder is renamed");
  assert.ok(doc.isDirty);

  // A text editor in front puts the document in a tab behind it. VS Code opens the renamed document only when its tab
  // is shown, so its edits must be in the file by then.
  const front = vscode.Uri.joinPath(root, "front.txt");
  await vscode.workspace.fs.writeFile(front, new TextEncoder().encode("in front"));
  await vscode.window.showTextDocument(front, { preview: false });
  const renamedFolder = vscode.Uri.joinPath(root, "moved");
  await rename(folder, renamedFolder);
  const renamedUri = vscode.Uri.joinPath(renamedFolder, "資料.ptica");
  const savedInFolder = await onDisk(renamedUri);
  assert.equal(savedInFolder.deck.slides[0]!.notes, "Unsaved before the folder is renamed", "renaming a folder saves the documents in it");
  assert.deepEqual(savedInFolder.images.photo, png);
  await vscode.commands.executeCommand("vscode.openWith", renamedUri, "ptica.archive");
  const inFolder = await open(renamedUri);
  assert.equal(notes(inFolder), "Unsaved before the folder is renamed");
  await untilEqual(
    () => [inFolder.isDirty, tabDirty(renamedUri), api.document(uri)],
    [false, false, undefined],
    "VS Code shows the renamed document as saved, and the document at the old path closes",
  );

  // A rename of the document in front, with unsaved edits again.
  edit(inFolder, "Unsaved before the file is moved");
  await until(() => tabDirty(renamedUri), "VS Code shows the edit of the renamed document as unsaved");
  const alone = vscode.Uri.joinPath(root, "alone", "Été.ptica");
  await vscode.workspace.fs.createDirectory(vscode.Uri.joinPath(alone, ".."));
  await rename(renamedUri, alone);
  assert.equal((await onDisk(alone)).deck.slides[0]!.notes, "Unsaved before the file is moved", "moving a file saves its document");
  const moved = await open(alone);
  assert.equal(notes(moved), "Unsaved before the file is moved");
  await untilEqual(() => [moved.isDirty, tabDirty(alone)], [false, false], "VS Code shows the moved document as saved");

  // The file changes on disk, as by Git, while the document has unsaved edits, so the save before the rename reports the
  // change instead of writing over it. The edits stay unsaved at the new path, where a save still reports the change.
  edit(moved, "Unsaved over a change on disk");
  const external = structuredClone((await onDisk(alone)).deck);
  external.slides[0]!.notes = "Changed on disk";
  const reloads = moved.reloads;
  await vscode.workspace.fs.writeFile(alone, officeSdk.saveDocument(external, { photo: png }));
  await moved.reloaded(reloads);
  assert.equal(notes(moved), "Unsaved over a change on disk");
  const conflict = vscode.Uri.joinPath(alone, "..", "conflict.ptica");
  await rename(alone, conflict);
  const carried = await open(conflict);
  assert.equal(notes(carried), "Unsaved over a change on disk", "edits that could not be saved move with the document");
  assert.ok(carried.isDirty);
  await until(() => tabDirty(conflict), "VS Code shows the edits of the renamed document as unsaved");
  assert.equal((await onDisk(conflict)).deck.slides[0]!.notes, "Changed on disk");
  const frame = await editorFrame(browser, "conflict");
  await frame.getByText("このファイルが、ほかの場所で変わりました。").waitFor();
  await vscode.commands.executeCommand("workbench.action.files.save");
  await frame.getByText("保存していません。").waitFor();
  assert.ok(carried.isDirty);
  assert.equal((await onDisk(conflict)).deck.slides[0]!.notes, "Changed on disk");
  await vscode.commands.executeCommand("vscode.openWith", conflict, "ptica.archive");
  await vscode.commands.executeCommand("workbench.action.files.revert");
  await untilEqual(() => notes(carried), "Changed on disk", "The revert reads the change on disk");
  await untilEqual(() => [carried.isDirty, tabDirty(conflict)], [false, false], "VS Code shows the reverted document as saved");

  // A rename into a folder that cannot be written fails after its save failed. A user that may write anywhere, and
  // Windows, where the mode of a folder does not stop a write, do not show this.
  if (process.platform !== "win32" && process.getuid?.() !== 0) {
    edit(carried, "Unsaved when the rename fails");
    const again = structuredClone((await onDisk(conflict)).deck);
    again.slides[0]!.notes = "Changed on disk again";
    const beforeChange = carried.reloads;
    await vscode.workspace.fs.writeFile(conflict, officeSdk.saveDocument(again, { photo: png }));
    await carried.reloaded(beforeChange);
    const locked = vscode.Uri.joinPath(root, "locked");
    await vscode.workspace.fs.createDirectory(locked);
    await chmod(locked.fsPath, 0o555);
    const later = vscode.Uri.joinPath(locked, "later.ptica");
    const failing = new vscode.WorkspaceEdit();
    failing.renameFile(conflict, later);
    const renamed = await Promise.resolve(vscode.workspace.applyEdit(failing)).catch(() => false);
    await chmod(locked.fsPath, 0o755);
    assert.equal(renamed, false, "the rename into a folder that cannot be written fails");
    assert.equal(notes(carried), "Unsaved when the rename fails", "the edits stay with the document at its path");
    assert.ok(carried.isDirty);
    await until(() => tabDirty(conflict), "VS Code shows the document as unsaved after its rename failed");
    const own = structuredClone(again);
    own.slides[0]!.notes = "Its own content";
    await vscode.workspace.fs.writeFile(later, officeSdk.saveDocument(own, { photo: png }));
    await vscode.commands.executeCommand("vscode.openWith", later, "ptica.archive");
    const opened = await open(later);
    assert.equal(notes(opened), "Its own content", "a file that appears at the new path later opens with its own content");
    await untilEqual(() => [opened.isDirty, tabDirty(later)], [false, false], "VS Code shows the file at the new path as saved");
    await vscode.commands.executeCommand("vscode.openWith", conflict, "ptica.archive");
    await vscode.commands.executeCommand("workbench.action.files.revert");
    await untilEqual(() => notes(carried), "Changed on disk again", "The revert reads the second change on disk");
    await untilEqual(() => tabDirty(conflict), false, "VS Code shows the document reverted again as saved");
  }
  await vscode.commands.executeCommand("workbench.action.closeAllEditors");
  console.log("VS Code: a rename saves the documents it moves, and edits that cannot be saved stay unsaved at the new path");
}
