import assert from "node:assert/strict";
import { chmod } from "node:fs/promises";
import { loadDocument, saveDocument } from "@ptica/extension-office/document";
import { createEmptyDeck, createFrame, createImage, createSlide } from "@ptica/extension-office/model";
import * as vscode from "vscode";
import { images as sampleImages } from "../../../packages/ooxml/examples/sample-deck.ts";
import { ScenarioDocument, testApi } from "./scenario-document.ts";

/**
 * VS Code opens a renamed document again from its file, without its undo stack and its unsaved edits. So a rename of a
 * document, or of a folder that holds it, saves the document first. Edits that cannot be saved, here because the file
 * changed on disk, stay unsaved in the document at the new path. When the rename fails too, they stay with the document
 * at its path, and do not show in a file that appears at the new path later.
 */
export async function checkMoves(root: vscode.Uri): Promise<void> {
  const api = await testApi();
  const png = sampleImages.gradient!;
  const settle = (ms = 500) => new Promise((resolve) => setTimeout(resolve, ms));
  const open = async (uri: vscode.Uri) => {
    for (let i = 0; i < 100 && !api.document(uri); i++) await settle(100);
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
  await vscode.workspace.fs.writeFile(uri, saveDocument(deck, { photo: png }));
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
  await settle();
  assert.equal(inFolder.isDirty, false);
  assert.equal(tabDirty(renamedUri), false, "VS Code shows the renamed document as saved");
  assert.equal(api.document(uri), undefined, "the document at the old path closes");

  // A rename of the document in front, with unsaved edits again.
  edit(inFolder, "Unsaved before the file is moved");
  await settle();
  assert.equal(tabDirty(renamedUri), true);
  const alone = vscode.Uri.joinPath(root, "alone", "Été.ptica");
  await vscode.workspace.fs.createDirectory(vscode.Uri.joinPath(alone, ".."));
  await rename(renamedUri, alone);
  assert.equal((await onDisk(alone)).deck.slides[0]!.notes, "Unsaved before the file is moved", "moving a file saves its document");
  const moved = await open(alone);
  assert.equal(notes(moved), "Unsaved before the file is moved");
  await settle();
  assert.equal(moved.isDirty, false);
  assert.equal(tabDirty(alone), false);

  // The file changes on disk, as by Git, while the document has unsaved edits, so the save before the rename reports the
  // change instead of writing over it. The edits stay unsaved at the new path, where a save still reports the change.
  edit(moved, "Unsaved over a change on disk");
  const external = structuredClone((await onDisk(alone)).deck);
  external.slides[0]!.notes = "Changed on disk";
  const reloads = moved.reloads;
  await vscode.workspace.fs.writeFile(alone, saveDocument(external, { photo: png }));
  await moved.reloaded(reloads);
  assert.equal(notes(moved), "Unsaved over a change on disk");
  const errors = api.errors().length;
  const conflict = vscode.Uri.joinPath(alone, "..", "conflict.ptica");
  await rename(alone, conflict);
  const carried = await open(conflict);
  assert.match(api.errors().slice(errors).join("\n"), /before the rename/, "the failed save before the rename is reported");
  assert.equal(notes(carried), "Unsaved over a change on disk", "edits that could not be saved move with the document");
  assert.ok(carried.isDirty);
  for (let i = 0; i < 100 && !tabDirty(conflict); i++) await settle(20);
  assert.equal(tabDirty(conflict), true, "VS Code shows the edits of the renamed document as unsaved");
  assert.equal((await onDisk(conflict)).deck.slides[0]!.notes, "Changed on disk");
  await assert.rejects(() => carried.save(), /changed externally/, "a save does not write over the change on disk");
  assert.ok(carried.isDirty);
  assert.equal((await onDisk(conflict)).deck.slides[0]!.notes, "Changed on disk");
  await vscode.commands.executeCommand("vscode.openWith", conflict, "ptica.archive");
  await vscode.commands.executeCommand("workbench.action.files.revert");
  for (let i = 0; i < 100 && notes(carried) !== "Changed on disk"; i++) await settle(20);
  assert.equal(notes(carried), "Changed on disk");
  await settle();
  assert.equal(carried.isDirty, false);
  assert.equal(tabDirty(conflict), false);

  // A rename into a folder that cannot be written fails after its save failed. A user that may write anywhere, and
  // Windows, where the mode of a folder does not stop a write, do not show this.
  if (process.platform !== "win32" && process.getuid?.() !== 0) {
    edit(carried, "Unsaved when the rename fails");
    const again = structuredClone((await onDisk(conflict)).deck);
    again.slides[0]!.notes = "Changed on disk again";
    const beforeChange = carried.reloads;
    await vscode.workspace.fs.writeFile(conflict, saveDocument(again, { photo: png }));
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
    for (let i = 0; i < 100 && !tabDirty(conflict); i++) await settle(20);
    assert.equal(tabDirty(conflict), true, "VS Code shows the document as unsaved after its rename failed");
    const own = structuredClone(again);
    own.slides[0]!.notes = "Its own content";
    await vscode.workspace.fs.writeFile(later, saveDocument(own, { photo: png }));
    await vscode.commands.executeCommand("vscode.openWith", later, "ptica.archive");
    const opened = await open(later);
    assert.equal(notes(opened), "Its own content", "a file that appears at the new path later opens with its own content");
    await settle();
    assert.equal(opened.isDirty, false);
    assert.equal(tabDirty(later), false);
    await vscode.commands.executeCommand("vscode.openWith", conflict, "ptica.archive");
    await vscode.commands.executeCommand("workbench.action.files.revert");
    for (let i = 0; i < 100 && notes(carried) !== "Changed on disk again"; i++) await settle(20);
    assert.equal(notes(carried), "Changed on disk again");
    await settle();
    assert.equal(tabDirty(conflict), false);
  }
  await vscode.commands.executeCommand("workbench.action.closeAllEditors");
  console.log("VS Code: a rename saves the documents it moves, and edits that cannot be saved stay unsaved at the new path");
}
