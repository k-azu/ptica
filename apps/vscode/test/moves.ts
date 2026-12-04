import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { type DocumentData, loadDocument, saveDocument } from "@ptica/extension-office/document";
import {
  createEmptyDeck,
  createFrame,
  createImage,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextRun,
} from "@ptica/extension-office/model";
import type { Browser, Frame } from "playwright";
import * as vscode from "vscode";
import { images as sampleImages } from "../../../packages/ooxml/examples/sample-deck.ts";
import { decodeProject, encodeProject, projectImages } from "../src/project.ts";
import { createJsonDocument, ScenarioDocument, testApi } from "./scenario-document.ts";

/**
 * Renaming a folder keeps the unsaved edits of the open documents in it. Moving a .ptica.json document away from its
 * images keeps them too, and so does changing only the case of its name. Saving writes its images next to it.
 */
export async function checkMoves(root: vscode.Uri): Promise<void> {
  const api = await testApi();
  const png = sampleImages.gradient!;
  const open = async (uri: vscode.Uri) => {
    for (let i = 0; i < 100 && !api.document(uri); i++) await new Promise((resolve) => setTimeout(resolve, 100));
    return new ScenarioDocument(api, uri);
  };
  for (const suffix of [".ptica.json", ".ptica"]) {
    const kind = suffix === ".ptica" ? "ptica" : "json";
    const folder = vscode.Uri.joinPath(root, `move-${kind}`);
    const uri = vscode.Uri.joinPath(folder, `資料${suffix}`);
    const deck = createEmptyDeck();
    deck.assets.push({ id: "photo", kind: "image", uri: "asset:photo", mimeType: "image/png", pixelWidth: 64, pixelHeight: 64 });
    deck.slides.push(createSlide("slide-1", [createImage("picture", "photo", createFrame(0, 0, 1000000, 1000000))]));
    await vscode.workspace.fs.createDirectory(vscode.Uri.joinPath(folder, "assets"));
    if (suffix === ".ptica") await vscode.workspace.fs.writeFile(uri, saveDocument(deck, { photo: png }));
    else {
      const path = `assets/${createHash("sha256").update(png).digest("hex")}.bin`;
      await vscode.workspace.fs.writeFile(vscode.Uri.joinPath(folder, path), png);
      await vscode.workspace.fs.writeFile(uri, new TextEncoder().encode(encodeProject(deck, { photo: path })));
    }
    await vscode.commands.executeCommand("vscode.openWith", uri, suffix === ".ptica" ? "ptica.archive" : "ptica.editor");
    const doc = await open(uri);
    const edited = decodeProject(doc.getText());
    edited.slides[0]!.notes = "Unsaved before the move";
    doc.replace(encodeProject(edited));
    assert.ok(doc.isDirty);

    // A text editor in front puts the document in a tab behind it. VS Code opens the renamed document only when its tab
    // is shown, so the extension opens it behind the editor in front, and VS Code counts its edits as unsaved.
    const front = vscode.Uri.joinPath(root, `front-${kind}.txt`);
    await vscode.workspace.fs.writeFile(front, new TextEncoder().encode("in front"));
    await vscode.window.showTextDocument(front, { preview: false });
    const renamedFolder = vscode.Uri.joinPath(root, `moved-${kind}`);
    const renameFolder = new vscode.WorkspaceEdit();
    renameFolder.renameFile(folder, renamedFolder);
    assert.ok(await vscode.workspace.applyEdit(renameFolder));
    const renamedUri = vscode.Uri.joinPath(renamedFolder, `資料${suffix}`);
    const inFolder = await open(renamedUri);
    assert.ok(api.document(renamedUri), `${suffix}: the renamed document opens before its tab is shown`);
    const activeUri = () => {
      const input = vscode.window.tabGroups.activeTabGroup.activeTab?.input;
      return input instanceof vscode.TabInputText || input instanceof vscode.TabInputCustom ? input.uri.toString() : undefined;
    };
    for (let i = 0; i < 100 && activeUri() !== front.toString(); i++) await new Promise((resolve) => setTimeout(resolve, 20));
    assert.equal(activeUri(), front.toString(), `${suffix}: the editor in front stays in front`);
    // The edits reach VS Code after the document opens.
    const renamedTabDirty = () =>
      vscode.window.tabGroups.all
        .flatMap((group) => group.tabs)
        .find(({ input }) => input instanceof vscode.TabInputCustom && input.uri.toString() === renamedUri.toString())?.isDirty;
    for (let i = 0; i < 100 && !renamedTabDirty(); i++) await new Promise((resolve) => setTimeout(resolve, 20));
    assert.ok(renamedTabDirty(), `${suffix}: VS Code counts the edits of the renamed document as unsaved`);
    await vscode.commands.executeCommand("vscode.openWith", renamedUri, suffix === ".ptica" ? "ptica.archive" : "ptica.editor");
    assert.equal(
      decodeProject(inFolder.getText()).slides[0]!.notes,
      "Unsaved before the move",
      `${suffix}: renaming the folder keeps unsaved edits`,
    );
    assert.ok(inFolder.isDirty);

    const alone = vscode.Uri.joinPath(root, `alone-${kind}`, `Été${suffix}`);
    await vscode.workspace.fs.createDirectory(vscode.Uri.joinPath(alone, ".."));
    const moveFile = new vscode.WorkspaceEdit();
    moveFile.renameFile(inFolder.uri, alone);
    assert.ok(await vscode.workspace.applyEdit(moveFile));
    let moved = await open(alone);
    assert.equal(
      decodeProject(moved.getText()).slides[0]!.notes,
      "Unsaved before the move",
      `${suffix}: moving the file keeps unsaved edits`,
    );

    // On a file system that ignores case, the new name of a rename that changes only the case already finds the file.
    // A copy of the file under the new name stands in for it here. The letter outside ASCII is encoded in the URI.
    const recased = vscode.Uri.joinPath(alone, "..", `été${suffix}`);
    await vscode.workspace.fs.writeFile(recased, await vscode.workspace.fs.readFile(alone));
    const changeCase = new vscode.WorkspaceEdit();
    changeCase.renameFile(alone, recased, { overwrite: true });
    assert.ok(await vscode.workspace.applyEdit(changeCase));
    moved = await open(recased);
    assert.equal(
      decodeProject(moved.getText()).slides[0]!.notes,
      "Unsaved before the move",
      `${suffix}: changing the case of the name keeps unsaved edits`,
    );
    assert.ok(moved.isDirty);

    assert.ok(await moved.save());
    assert.equal(moved.isDirty, false);
    const bytes = await vscode.workspace.fs.readFile(moved.uri);
    let saved: DocumentData;
    if (suffix === ".ptica") saved = loadDocument(bytes);
    else {
      const text = new TextDecoder().decode(bytes);
      const files = projectImages(text);
      saved = {
        deck: decodeProject(text),
        images: { photo: await vscode.workspace.fs.readFile(vscode.Uri.joinPath(moved.uri, "..", files.photo!)) },
      };
    }
    assert.equal(saved.deck.slides[0]!.notes, "Unsaved before the move");
    assert.deepEqual(new Uint8Array(saved.images.photo!), png, `${suffix}: the moved document saves its images`);

    // A document without unsaved edits in a tab behind another editor keeps its history through a rename and back. Its
    // document opens when its tab is shown.
    const viewType = suffix === ".ptica" ? "ptica.archive" : "ptica.editor";
    const sleep = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms));
    await vscode.window.showTextDocument(front, { preview: false });
    const away = vscode.Uri.joinPath(moved.uri, "..", `away${suffix}`);
    for (const [from, to] of [
      [moved.uri, away],
      [away, moved.uri],
    ] as const) {
      const there = new vscode.WorkspaceEdit();
      there.renameFile(from, to);
      assert.ok(await vscode.workspace.applyEdit(there));
      await sleep(500);
    }
    await vscode.commands.executeCommand("vscode.openWith", moved.uri, viewType);
    moved = await open(moved.uri);
    await sleep(500);
    await vscode.commands.executeCommand("undo");
    await sleep(500);
    assert.notEqual(
      decodeProject(moved.getText()).slides[0]!.notes,
      "Unsaved before the move",
      `${suffix}: a rename and back keeps the history of a document behind another editor`,
    );
    await vscode.commands.executeCommand("redo");
    await sleep(500);
    assert.equal(decodeProject(moved.getText()).slides[0]!.notes, "Unsaved before the move");
    assert.equal(moved.isDirty, false);

    // A document without unsaved edits that moves away from its images writes them next to it, so that it opens again.
    // A .ptica.json behind another editor opens to write them before its tab is shown, and the editor in front, here a
    // diff, comes back to the front.
    const other = vscode.Uri.joinPath(root, `other-${kind}.txt`);
    await vscode.workspace.fs.writeFile(other, new TextEncoder().encode("other"));
    await vscode.commands.executeCommand("vscode.diff", front, other, "front ↔ other", { preview: false });
    const clean = vscode.Uri.joinPath(root, `clean-${kind}`, `資料${suffix}`);
    await vscode.workspace.fs.createDirectory(vscode.Uri.joinPath(clean, ".."));
    const moveClean = new vscode.WorkspaceEdit();
    moveClean.renameFile(moved.uri, clean);
    assert.ok(await vscode.workspace.applyEdit(moveClean));
    if (suffix === ".ptica.json") {
      const image = vscode.Uri.joinPath(
        clean,
        "..",
        projectImages(new TextDecoder().decode(await vscode.workspace.fs.readFile(clean))).photo!,
      );
      const written = () =>
        vscode.workspace.fs.stat(image).then(
          () => true,
          () => false,
        );
      for (let i = 0; i < 100 && !(await written()); i++) await sleep(50);
      assert.ok(await written(), `${suffix}: a moved file behind another editor writes its images next to it`);
      const diffInFront = () => vscode.window.tabGroups.activeTabGroup.activeTab?.input instanceof vscode.TabInputTextDiff;
      for (let i = 0; i < 100 && !diffInFront(); i++) await sleep(20);
      assert.ok(diffInFront(), `${suffix}: a diff in front of a moved file stays in front`);
    } else await vscode.commands.executeCommand("vscode.openWith", clean, viewType);
    assert.equal((await open(clean)).isDirty, false);
    await vscode.commands.executeCommand("workbench.action.closeAllEditors");
    await vscode.commands.executeCommand("vscode.openWith", clean, suffix === ".ptica" ? "ptica.archive" : "ptica.editor");
    const reopened = await open(clean);
    assert.equal(decodeProject(reopened.getText()).slides[0]!.notes, "Unsaved before the move", `${suffix}: the moved file opens again`);
    await vscode.commands.executeCommand("workbench.action.closeAllEditors");
  }
  await checkRenameOverOpenDocument(root);
  console.log(
    "VS Code: renaming a folder and moving a file away from its images keep unsaved edits, saving writes the images, and a moved file opens again",
  );
}

/**
 * Renaming a folder keeps the unsaved edits of its documents when the file changed on disk during the edits, and when the
 * view of a document is in IME composition and cannot hand over its input.
 */
export async function checkFolderRenameWhileBusy(root: vscode.Uri, browser: Browser): Promise<void> {
  const api = await testApi();
  const open = async (uri: vscode.Uri) => {
    for (let i = 0; i < 100 && !api.document(uri); i++) await new Promise((resolve) => setTimeout(resolve, 100));
    return new ScenarioDocument(api, uri);
  };
  for (const suffix of [".ptica.json", ".ptica"]) {
    const kind = suffix === ".ptica" ? "ptica" : "json";
    const folder = vscode.Uri.joinPath(root, `busy-${kind}`);
    const uri = vscode.Uri.joinPath(folder, `資料${suffix}`);
    const elementId = `busy-text-${kind}`;
    const write = async (notes: string, target = uri) => {
      const deck = createEmptyDeck();
      const shape = createShape(elementId, "rect", createFrame(500000, 500000, 4000000, 1000000));
      shape.text = createTextBody([createParagraph([createTextRun("Text")])]);
      deck.slides.push(createSlide("slide-1", [shape]));
      deck.slides[0]!.notes = notes;
      await vscode.workspace.fs.writeFile(
        target,
        suffix === ".ptica" ? saveDocument(deck, {}) : new TextEncoder().encode(encodeProject(deck)),
      );
    };
    await vscode.workspace.fs.createDirectory(folder);
    await write("Saved");
    await vscode.commands.executeCommand("vscode.openWith", uri, suffix === ".ptica" ? "ptica.archive" : "ptica.editor");
    const doc = await open(uri);
    const edited = decodeProject(doc.getText());
    edited.slides[0]!.notes = "Unsaved before the rename";
    doc.replace(encodeProject(edited));
    // The file changes on disk, as by Git, while the document has unsaved edits.
    const reloads = doc.reloads;
    await write("Changed on disk");
    await doc.reloaded(reloads);
    assert.ok(doc.isDirty);

    let frame: Frame | undefined;
    for (let i = 0; i < 100 && !frame; i++) {
      for (const context of browser.contexts())
        for (const page of context.pages())
          for (const candidate of page.frames())
            if (
              !frame &&
              (await candidate
                .locator(`.pg-canvas [data-element-id="${elementId}"]`)
                .count()
                .catch(() => 0))
            )
              frame = candidate;
      if (!frame) await new Promise((resolve) => setTimeout(resolve, 100));
    }
    assert.ok(frame);
    await frame.locator(`.pg-canvas [data-element-id="${elementId}"]`).first().dblclick();
    const editable = frame.locator('[contenteditable="true"]');
    await editable.focus();
    await editable.evaluate((node) => node.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true })));

    const renamed = vscode.Uri.joinPath(root, `busy-moved-${kind}`);
    const rename = new vscode.WorkspaceEdit();
    rename.renameFile(folder, renamed);
    assert.ok(await vscode.workspace.applyEdit(rename));
    const moved = await open(vscode.Uri.joinPath(renamed, `資料${suffix}`));
    assert.equal(
      decodeProject(moved.getText()).slides[0]!.notes,
      "Unsaved before the rename",
      `${suffix}: a folder rename keeps unsaved edits during IME composition and after a change on disk`,
    );
    assert.ok(moved.isDirty);
    // Saving reports the change on disk instead of overwriting it. VS Code saves nothing until it has replaced the editor
    // of the old path, and then the extension reports the change.
    let saveError: unknown;
    for (let i = 0; i < 100 && !saveError; i++) {
      try {
        assert.equal(await vscode.workspace.save(moved.uri), undefined, `${suffix}: saving does not overwrite the change on disk`);
        await new Promise((resolve) => setTimeout(resolve, 100));
      } catch (error) {
        saveError = error;
      }
    }
    assert.match(String(saveError), /changed externally/);
    const disk = await vscode.workspace.fs.readFile(moved.uri);
    const notes =
      suffix === ".ptica" ? loadDocument(disk).deck.slides[0]!.notes : decodeProject(new TextDecoder().decode(disk)).slides[0]!.notes;
    assert.equal(notes, "Changed on disk", `${suffix}: saving after the rename does not overwrite the change on disk`);
    assert.ok(moved.isDirty);
    await vscode.commands.executeCommand("workbench.action.files.revert");
    await vscode.commands.executeCommand("workbench.action.closeAllEditors");

    // A change on disk that a document without unsaved edits has not read yet when its folder is renamed reaches the
    // renamed document.
    const pendingFolder = vscode.Uri.joinPath(root, `pending-${kind}`);
    const pendingUri = vscode.Uri.joinPath(pendingFolder, `資料${suffix}`);
    await vscode.workspace.fs.createDirectory(pendingFolder);
    await write("Saved", pendingUri);
    await vscode.commands.executeCommand("vscode.openWith", pendingUri, suffix === ".ptica" ? "ptica.archive" : "ptica.editor");
    await open(pendingUri);
    await write("Changed just before the rename", pendingUri);
    const renamePending = new vscode.WorkspaceEdit();
    const pendingMoved = vscode.Uri.joinPath(root, `pending-moved-${kind}`, `資料${suffix}`);
    renamePending.renameFile(pendingFolder, vscode.Uri.joinPath(pendingMoved, ".."));
    assert.ok(await vscode.workspace.applyEdit(renamePending));
    const pending = await open(pendingMoved);
    for (let i = 0; i < 100 && decodeProject(pending.getText()).slides[0]!.notes !== "Changed just before the rename"; i++)
      await new Promise((resolve) => setTimeout(resolve, 100));
    assert.equal(
      decodeProject(pending.getText()).slides[0]!.notes,
      "Changed just before the rename",
      `${suffix}: the renamed document reads a pending change`,
    );
    assert.equal(pending.isDirty, false);
    await vscode.commands.executeCommand("workbench.action.closeAllEditors");
  }
  console.log("VS Code: a folder rename keeps unsaved edits during IME composition and after a change on disk, and reads a pending change");
}

/**
 * A rename with overwrite onto a document open in another tab. VS Code closes that tab and shows the renamed document at
 * its path, which keeps its unsaved edits.
 */
async function checkRenameOverOpenDocument(root: vscode.Uri): Promise<void> {
  const api = await testApi();
  const open = async (uri: vscode.Uri) => {
    for (let i = 0; i < 100 && !api.document(uri); i++) await new Promise((resolve) => setTimeout(resolve, 100));
    return new ScenarioDocument(api, uri);
  };
  const pause = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms));
  const replaced = vscode.Uri.joinPath(root, "replace", "target.ptica.json");
  const replacing = vscode.Uri.joinPath(root, "replace", "source.ptica.json");
  await createJsonDocument(replaced);
  await createJsonDocument(replacing);
  await open(replaced);
  const source = await open(replacing);
  const moving = decodeProject(source.getText());
  moving.slides[0]!.notes = "Unsaved in the renamed document";
  source.replace(encodeProject(moving));
  await pause(500);
  const replace = new vscode.WorkspaceEdit();
  replace.renameFile(replacing, replaced, { overwrite: true });
  assert.ok(await vscode.workspace.applyEdit(replace));
  const target = await open(replaced);
  const notes = () => decodeProject(target.getText()).slides[0]!.notes;
  for (let i = 0; i < 100 && notes() !== "Unsaved in the renamed document"; i++) await pause(50);
  assert.equal(notes(), "Unsaved in the renamed document", "a rename over an open document keeps its unsaved edits");
  assert.ok(target.isDirty);
  await vscode.commands.executeCommand("vscode.openWith", replaced, "ptica.editor");
  await vscode.commands.executeCommand("workbench.action.files.revert");
  await vscode.commands.executeCommand("workbench.action.closeAllEditors");
}
