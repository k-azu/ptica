import assert from "node:assert/strict";
import type { Browser, Locator } from "playwright";
import * as vscode from "vscode";
import { loadDocument, officeSdk } from "../../../tests/fixtures/office-sdk.ts";
import { createDocument, ScenarioDocument, testApi } from "./scenario-document.ts";
import { editorFrame, until, untilEqual, vscodeMessages } from "./wait.ts";

/**
 * Another program, such as Git, writes the file while the document has unsaved edits. The view tells of it at once, the
 * edits stay, and no save writes over the file before the person says so.
 */
export async function checkFileChanges(root: vscode.Uri, browser: Browser): Promise<void> {
  const api = await testApi();
  const uri = vscode.Uri.joinPath(root, "file-changes", "deck.ptica");
  await createDocument(uri);
  await until(() => api.document(uri), "The extension opens the document");
  const doc = new ScenarioDocument(api, uri);
  const frame = await editorFrame(browser, "deck");
  const bar = frame.getByRole("region", { name: "ファイルの変更" });
  const says = (text: string) => bar.getByText(text).waitFor();
  const press = (scope: Locator, name: string) => scope.getByRole("button", { name, exact: true }).click();
  const gone = () => bar.waitFor({ state: "hidden" });
  const tabDirty = () =>
    vscode.window.tabGroups.all
      .flatMap((group) => group.tabs)
      .find(({ input }) => input instanceof vscode.TabInputCustom && input.uri.toString() === uri.toString())?.isDirty;
  const notes = () => doc.deck.slides[0]!.notes;
  const onDisk = async () => loadDocument(await vscode.workspace.fs.readFile(uri)).deck.slides[0]!.notes;
  const withNotes = (text: string) => {
    const deck = doc.deck;
    deck.slides[0]!.notes = text;
    return deck;
  };
  const edit = async (text: string) => {
    doc.replace(withNotes(text));
    await until(tabDirty, "VS Code shows the edit as unsaved");
  };
  const writeOutside = (text: string) => vscode.workspace.fs.writeFile(uri, officeSdk.saveDocument(withNotes(text), {}));
  const original = await vscode.workspace.fs.readFile(uri);
  const told = "このファイルが、ほかの場所で変わりました。";

  // The file changes and changes back, which leaves nothing at stake.
  await edit("mine");
  await writeOutside("theirs");
  await says(told);
  assert.deepEqual([notes(), doc.isDirty, tabDirty()], ["mine", true, true], "the unsaved edits stay");
  await vscode.workspace.fs.writeFile(uri, original);
  await gone();

  // A save is refused until the person agrees to lose what the bar names.
  await writeOutside("theirs");
  await says(told);
  await vscode.commands.executeCommand("workbench.action.files.save");
  await says("保存していません。上書きすると、ほかの場所での変更（スライド 1）が失われます。");
  assert.deepEqual([await onDisk(), doc.isDirty, tabDirty()], ["theirs", true, true], "a refused save changes nothing");
  const messages = async () => (await vscodeMessages(browser)).filter((text) => text.includes("deck.ptica"));
  assert.deepEqual(await messages(), [], "VS Code shows no message of its own while the view asks");
  await press(bar, "このまま続ける");
  await gone();
  await vscode.commands.executeCommand("workbench.action.files.save");
  await says("保存していません。");
  assert.equal(await onDisk(), "theirs", "a save asks again after the person went on");
  await press(bar, "上書きして保存");
  await gone();
  await untilEqual(async () => [await onDisk(), doc.isDirty, tabDirty()], ["mine", false, false], "the file has the edits");

  // A deleted file has nothing to lose, and a file that comes back with other content does.
  await edit("mine again");
  await writeOutside("theirs");
  await says(told);
  await vscode.workspace.fs.delete(uri);
  await gone();
  await writeOutside("theirs, new file");
  await says(told);
  await vscode.workspace.fs.delete(uri);
  await gone();
  assert.ok(await doc.save());
  await untilEqual(async () => [await onDisk(), tabDirty()], ["mine again", false], "a save writes a deleted file again");

  // The content of the file takes the place of the edits, and undo brings them back.
  await edit("typed for an hour");
  await writeOutside("theirs");
  await says(told);
  await press(bar, "ファイルの内容にする");
  await gone();
  await untilEqual(() => [notes(), doc.isDirty, tabDirty()], ["theirs", false, false], "the document has the content of the file");
  assert.equal(await onDisk(), "theirs");
  await vscode.commands.executeCommand("undo");
  await says(told);
  await untilEqual(() => [notes(), doc.isDirty, tabDirty()], ["typed for an hour", true, true], "undo brings the edits back");
  await vscode.commands.executeCommand("redo");
  await gone();
  await untilEqual(() => [notes(), doc.isDirty, tabDirty()], ["theirs", false, false], "redo takes the content of the file again");

  // The comparison follows the file and ends with the conflict.
  await edit("mine");
  await writeOutside("theirs, once");
  await says(told);
  await press(bar, "違いを見る");
  const comparison = frame.getByRole("region", { name: "ファイルとの違いを確認" });
  await comparison.getByText("変更 1件").click();
  await comparison.getByText("theirs, once").waitFor();
  await writeOutside("theirs, twice");
  await comparison.getByText("theirs, twice").waitFor();
  await writeOutside("theirs");
  await gone();
  await comparison.waitFor({ state: "hidden" });

  // Behind another tab the view cannot ask, so VS Code tells of the refused save once and leads to the document.
  await writeOutside("theirs, unseen");
  await says(told);
  const front = vscode.Uri.joinPath(uri, "..", "front.txt");
  await vscode.workspace.fs.writeFile(front, new TextEncoder().encode("in front"));
  await vscode.window.showTextDocument(front, { preview: false });
  await vscode.commands.executeCommand("workbench.action.files.saveAll");
  await until(
    async () => (await vscodeMessages(browser)).some((text) => text.includes("deck.ptica is not saved")),
    "VS Code tells of the save",
  );
  const workbench = browser.contexts().flatMap((context) => context.pages());
  for (const page of workbench) {
    const show = page.getByRole("button", { name: "Show Document" });
    if (await show.count()) await show.click();
  }
  await says("保存していません。");
  assert.equal(await onDisk(), "theirs, unseen");
  await press(bar, "このまま続ける");
  await gone();

  // What the person closed the bar for is that content of the file only.
  await writeOutside("theirs, a third time");
  await says(told);
  await press(bar, "このまま続ける");
  await gone();
  await writeOutside("theirs, a fourth time");
  await says(told);
  await vscode.commands.executeCommand("workbench.action.files.revert");
  await gone();
  await untilEqual(() => [notes(), doc.isDirty, tabDirty()], ["theirs, a fourth time", false, false], "a revert ends the conflict");

  // Without unsaved edits the document takes the change, and the view tells of all writes together.
  const notices = frame.locator(".pg-notice-text");
  await untilEqual(() => notices.count(), 0, "a revert that the person asked for needs no notice");
  for (const text of ["pulled", "pulled again"]) {
    await writeOutside(text);
    await untilEqual(notes, text, "the document takes the change of the file");
  }
  await untilEqual(() => notices.allTextContents(), ["ファイルの変更を読み込みました"], "the view tells of the read");
  assert.deepEqual([doc.isDirty, tabDirty()], [false, false]);
  await vscode.commands.executeCommand("workbench.action.closeAllEditors");
  console.log("VS Code: a change of the file while there are unsaved edits is told at once, and no save writes over it unasked");
}
