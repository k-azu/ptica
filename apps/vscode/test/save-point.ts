import assert from "node:assert/strict";
import type { Browser } from "playwright";
import * as vscode from "vscode";
import { createDocument, ScenarioDocument, testApi } from "./scenario-document.ts";
import { editorFrame, sleep, until, untilEqual, vscodeMessages } from "./wait.ts";

/**
 * VS Code decides from its own undo stack whether a document has unsaved edits. It keeps the position of its save point
 * when an edit drops the edits after the current one, so a later edit at that position made VS Code show a document with
 * unsaved edits as saved. It shows a document as saved after a revert that failed too.
 */
export async function checkSavePoint(root: vscode.Uri, browser: Browser): Promise<void> {
  const api = await testApi();
  const uri = vscode.Uri.joinPath(root, "save-point", "deck.ptica");
  await createDocument(uri);
  await until(() => api.document(uri), "The extension opens the document");
  const doc = new ScenarioDocument(api, uri);
  const tab = () =>
    vscode.window.tabGroups.all
      .flatMap((group) => group.tabs)
      .find(
        ({ input }) =>
          input instanceof vscode.TabInputCustom && input.viewType === "ptica.archive" && input.uri.toString() === uri.toString(),
      );
  // VS Code takes the edits that the extension reports a moment later, and the extension compares its state with the tab
  // a moment after that.
  const settle = (ms = 700) => sleep(ms);
  const notes = () => doc.deck.slides[0]!.notes;
  const edit = (text: string) => {
    const deck = doc.deck;
    deck.slides[0]!.notes = text;
    doc.replace(deck);
  };
  edit("A");
  edit("B");
  // VS Code takes the edits in the order the extension reports them, and before the save that the test asks for next.
  await until(() => tab()?.isDirty === true, "VS Code shows the edits as unsaved");
  assert.ok(await doc.save());
  await until(() => tab()?.isDirty === false, "VS Code shows the saved document as saved");
  // Undo to the saved version and redo keep the document and VS Code in step.
  await vscode.commands.executeCommand("undo");
  await untilEqual(() => [notes(), tab()?.isDirty], ["A", true], "Undo to the saved version shows the edit before it as unsaved");
  await vscode.commands.executeCommand("redo");
  await untilEqual(() => [doc.isDirty, tab()?.isDirty], [false, false], "VS Code shows the saved version as saved after undo and redo");
  await vscode.commands.executeCommand("undo");
  await vscode.commands.executeCommand("undo");
  assert.equal(notes(), "");
  edit("C");
  edit("D");
  // D is at the position of the save point that VS Code kept. The tab shows the edits as unsaved before VS Code takes D
  // in too, so only time shows that it stays unsaved.
  await settle();
  assert.equal(tab()?.isDirty, true, "VS Code shows a document with unsaved edits as unsaved");
  assert.ok(doc.isDirty);

  // A file that cannot be read makes the revert fail, and the edits stay unsaved.
  const saved = await vscode.workspace.fs.readFile(uri);
  const errors = api.failures().length;
  await vscode.workspace.fs.writeFile(uri, new TextEncoder().encode("{"));
  await vscode.commands.executeCommand("workbench.action.files.revert");
  await until(() => /Cannot revert deck\.ptica/.test(api.failures().slice(errors).join("\n")), "The revert of the file fails");
  assert.equal(notes(), "D");
  await until(() => tab()?.isDirty === true, "VS Code keeps a document unsaved when its revert fails");
  const failure = (await editorFrame(browser, "deck")).locator(".pg-notice-error .pg-notice-text");
  assert.deepEqual(await failure.allTextContents(), [
    "保存した内容に戻せませんでした。ファイルが途中で切れているか、壊れています。保存し直したものか、Git の前の版を使ってください。",
  ]);
  assert.deepEqual(
    (await vscodeMessages(browser)).filter((text) => /revert/i.test(text)),
    [],
    "VS Code does not tell of it a second time",
  );
  await vscode.workspace.fs.writeFile(uri, saved);
  await vscode.commands.executeCommand("workbench.action.files.revert");
  // VS Code shows the document as saved before the extension has read the file.
  await untilEqual(notes, "B", "The revert reads the file");
  await untilEqual(() => [doc.isDirty, tab()?.isDirty], [false, false], "VS Code shows a reverted document as saved");
  // VS Code returns to the position of its save point and keeps the edits before it. Undo returns to the version of
  // such an edit, and an edit brings VS Code back to the position of its save point.
  await vscode.commands.executeCommand("undo");
  await untilEqual(() => [notes(), doc.isDirty, tab()?.isDirty], ["C", true, true], "Undo after the revert returns to an unsaved edit");
  edit("F");
  // The tab shows the edits as unsaved before VS Code takes F in too, so only time shows that it stays unsaved.
  await settle();
  assert.equal(tab()?.isDirty, true, "VS Code shows an edit after a revert to a dropped save point as unsaved");
  assert.ok(await doc.save());
  await until(() => tab()?.isDirty === false, "VS Code shows the saved document as saved");
  assert.equal(doc.isDirty, false);

  // VS Code takes an edit in a moment after the extension reports it, and until then its tab shows the state before the
  // edit. Here its window is busy past the moment when the extension compares a moment after the save. The extension
  // once took the tab for saved while the document had the edit, and reported a change of content, which kept the
  // document unsaved in VS Code after an undo back to the saved version.
  const workbench = browser
    .contexts()
    .flatMap((context) => context.pages())
    .find((page) => page.url().includes("workbench"));
  assert.ok(workbench, "the test finds the page of the VS Code window");
  const busy = workbench.evaluate(() => {
    const end = Date.now() + 1000;
    while (Date.now() < end);
  });
  // Let the busy loop start before the edit. The window answers nothing while it runs, so the wait is fixed.
  await sleep(100);
  const late = doc.deck;
  late.slides[0]!.notes = "Taken in late";
  doc.replace(late);
  await busy;
  await until(() => tab()?.isDirty === true, "VS Code shows the edit that it took in late as unsaved");
  await vscode.commands.executeCommand("undo");
  await untilEqual(
    () => [notes(), doc.isDirty, tab()?.isDirty],
    ["F", false, false],
    "VS Code shows the saved version as saved after an undo of an edit that it took in late",
  );

  // Another custom editor can show the same file in a tab of its own, here the Markdown preview in the first group. The
  // extension once took the state of that tab for the state of the slides, which then stayed unsaved after an undo.
  await vscode.commands.executeCommand("workbench.action.closeAllEditors");
  await vscode.commands.executeCommand("vscode.openWith", uri, "vscode.markdown.preview.editor", vscode.ViewColumn.One);
  await vscode.commands.executeCommand("vscode.openWith", uri, "ptica.archive", vscode.ViewColumn.Two);
  await until(() => api.document(uri), "The extension opens the document again");
  const preview = () =>
    vscode.window.tabGroups.all
      .flatMap((group) => group.tabs)
      .find(({ input }) => input instanceof vscode.TabInputCustom && input.viewType === "vscode.markdown.preview.editor");
  assert.ok(preview() && tab(), "the file is open in the preview and in the slide editor");
  edit("G");
  await until(() => tab()?.isDirty === true, "VS Code shows the edit as unsaved while another editor has the file");
  await vscode.commands.executeCommand("undo");
  await untilEqual(
    () => [doc.isDirty, tab()?.isDirty],
    [false, false],
    "the slides show as saved after an undo while another editor has the file",
  );
  assert.ok(await vscode.window.tabGroups.close(preview()!));
  await vscode.commands.executeCommand("workbench.action.editorLayoutSingle");
  await vscode.commands.executeCommand("vscode.openWith", uri, "ptica.archive");

  // Closing a document without saving reverts it, and VS Code closes its editor without waiting. A file that is gone
  // then shows no error for the closed document.
  edit("H");
  await until(() => tab()?.isDirty === true, "VS Code shows the edit as unsaved before the file is deleted");
  await vscode.workspace.fs.delete(uri);
  await vscode.commands.executeCommand("vscode.openWith", uri, "ptica.archive");
  const shown = api.failures().length;
  await vscode.commands.executeCommand("workbench.action.revertAndCloseActiveEditor");
  // The check is that no error appears, which a wait on a state cannot show.
  await settle(1000);
  assert.equal(tab(), undefined);
  assert.deepEqual(
    api
      .failures()
      .slice(shown)
      .filter((message) => message.startsWith("Cannot revert")),
    [],
    "closing a document without saving shows no error when its file is gone",
  );
  await vscode.commands.executeCommand("workbench.action.closeAllEditors");
  console.log("VS Code: a document stays unsaved at the position of a dropped save point and after a failed revert");
}
