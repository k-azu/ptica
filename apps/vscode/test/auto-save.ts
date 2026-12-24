import assert from "node:assert/strict";
import { chmod } from "node:fs/promises";
import type { Browser } from "playwright";
import * as vscode from "vscode";
import { loadDocument } from "../../../tests/fixtures/office-sdk.ts";
import { createDocument, ScenarioDocument, testApi } from "./scenario-document.ts";
import { editorFrame, sleep, until, untilEqual, vscodeMessages } from "./wait.ts";

/** A project that still has the old setting of the extension is told once what to set instead. */
export async function checkOldAutoSave(browser: Browser): Promise<void> {
  const workbench = browser
    .contexts()
    .flatMap((context) => context.pages())
    .find((page) => page.url().includes("workbench"))!;
  const message = workbench.locator(".notifications-toasts .notification-list-item", { hasText: "files.autoSave" });
  await message.waitFor();
  await message.getByRole("button", { name: "Open Setting" }).click();
  await workbench.locator(".settings-editor").getByText("Auto Save", { exact: true }).first().waitFor();
  await vscode.commands.executeCommand("workbench.action.closeActiveEditor");
}

/** VS Code's own setting saves slide documents, as it saves the files of other editors. */
export async function checkAutoSave(root: vscode.Uri, browser: Browser): Promise<void> {
  const api = await testApi();
  const settings = vscode.workspace.getConfiguration();
  const keys = ["files.autoSave", "files.autoSaveDelay"];
  const before = keys.map((key) => settings.inspect(key)?.workspaceValue);
  const autoSave = (mode: string) => settings.update("files.autoSave", mode, vscode.ConfigurationTarget.Workspace);
  const uri = vscode.Uri.joinPath(root, "auto-save", "deck.ptica");
  const other = vscode.Uri.joinPath(root, "auto-save", "other.txt");
  try {
    await autoSave("off");
    await settings.update("files.autoSaveDelay", 300, vscode.ConfigurationTarget.Workspace);
    await createDocument(uri);
    await vscode.workspace.fs.writeFile(other, new Uint8Array());
    const doc = new ScenarioDocument(api, uri);
    const frame = await editorFrame(browser, "deck");
    const page = frame.page();
    const notes = frame.getByLabel("発表者ノート本文");
    const tab = () =>
      vscode.window.tabGroups.all
        .flatMap((group) => group.tabs)
        .find(({ input }) => input instanceof vscode.TabInputCustom && input.uri.toString() === uri.toString());
    const onDisk = async () => loadDocument(await vscode.workspace.fs.readFile(uri)).deck.slides[0]!.notes;
    const type = async (text: string) => {
      await notes.fill(text);
      await until(() => tab()?.isDirty, "VS Code shows the typing as unsaved");
    };
    const saved = (text: string, message: string) =>
      untilEqual(async () => [tab()?.isDirty, doc.isDirty, await onDisk()], [false, false, text], message);
    if (!(await frame.getByRole("tab", { name: "ノート", exact: true }).isVisible())) await frame.locator(".pg-panel-toggle").click();
    await frame.getByRole("tab", { name: "ノート", exact: true }).click();

    await type("off");
    // Longer than the delay, since the check is that no save happens.
    await sleep(800);
    assert.equal(await onDisk(), "", "nothing saves while the setting is off");
    await autoSave("afterDelay");
    await saved("off", "turning the setting on saves the edits made before");
    await type("after a delay");
    await saved("after a delay", "a pause saves");
    await vscode.commands.executeCommand("undo");
    await saved("off", "undo is saved too");
    await vscode.commands.executeCommand("redo");
    await saved("after a delay", "and so is redo");

    await autoSave("onFocusChange");
    await type("on a change of the focus");
    await sleep(800);
    assert.equal(await onDisk(), "after a delay", "time alone saves nothing in this mode");
    await vscode.window.showTextDocument(other);
    await saved("on a change of the focus", "going to another editor saves");
    await vscode.commands.executeCommand("vscode.openWith", uri, "ptica.archive");

    await autoSave("onWindowChange");
    await type("on a change of the window");
    await vscode.window.showTextDocument(other);
    await vscode.commands.executeCommand("vscode.openWith", uri, "ptica.archive");
    await sleep(800);
    assert.equal(await onDisk(), "on a change of the focus", "another editor of the same window saves nothing in this mode");
    const windows = page.context().pages();
    await vscode.commands.executeCommand("workbench.action.newEmptyEditorWindow");
    await saved("on a change of the window", "going to another window saves");
    await until(() => page.context().pages().length > windows.length, "The other window opens");
    for (const window of page.context().pages()) if (!windows.includes(window)) await window.evaluate(() => globalThis.close());
    await until(() => page.context().pages().length === windows.length, "The other window closes");

    // A save during a composition takes what was there before it, and neither ends it nor waits for it.
    await autoSave("afterDelay");
    await frame.locator(".pg-canvas [data-element-id]").first().dblclick();
    const editable = frame.locator('[contenteditable="true"]');
    await editable.waitFor();
    const ime = await page
      .context()
      .newCDPSession(frame)
      .catch(() => page.context().newCDPSession(page));
    const texts = async () => JSON.stringify(loadDocument(await vscode.workspace.fs.readFile(uri)).deck.slides[0]!.elements);
    await page.keyboard.type("before ");
    await ime.send("Input.imeSetComposition", { text: "へんかん", selectionStart: 4, selectionEnd: 4 });
    await until(async () => (await editable.textContent())?.includes("へんかん"), "The composition shows in the text");
    await until(async () => (await texts()).includes("before "), "the text before the composition is saved");
    // Longer than the 5 seconds for which a write of an agent waits for a composition. No save waits for one.
    await sleep(6000);
    assert.ok(!(await texts()).includes("へんかん"), "what is not decided yet is not saved");
    assert.ok((await editable.textContent())?.includes("へんかん"), "the composition goes on");
    const messages = async () => (await vscodeMessages(browser)).filter((message) => message.includes("deck.ptica"));
    assert.deepEqual(await messages(), []);
    assert.equal(await frame.locator(".pg-notice-error").count(), 0);
    await ime.send("Input.insertText", { text: "変換" });
    await until(async () => (await texts()).includes("before 変換"), "the composed text is saved once it is finished");
    await page.keyboard.press("Escape");
    await until(() => tab()?.isDirty === false, "VS Code shows the document as saved");

    // A save that fails is reported, and the next change saves again.
    const failure = frame.locator(".pg-notice-error");
    await chmod(uri.fsPath, 0o444);
    await type("not writable");
    await until(
      async () => /文書を保存できませんでした。ファイルの権限/.test((await failure.textContent({ timeout: 100 }).catch(() => null)) ?? ""),
      "a save that failed by itself is reported",
    );
    assert.deepEqual(await messages(), [], "VS Code tells of nothing that the editor tells of");
    assert.deepEqual([tab()?.isDirty, doc.isDirty], [true, true], "the edits stay unsaved");
    await chmod(uri.fsPath, 0o644);
    await type("writable again");
    await saved("writable again", "the next change saves again");
    await vscode.commands.executeCommand("workbench.action.closeAllEditors");
    console.log("VS Code: each mode of files.autoSave saves slide documents, during a composition too, and a failed save is reported");
  } finally {
    for (let i = 0; i < keys.length; i++) await settings.update(keys[i]!, before[i], vscode.ConfigurationTarget.Workspace);
  }
}
