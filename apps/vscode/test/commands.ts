import assert from "node:assert/strict";
import { chmod } from "node:fs/promises";
import type { Browser, Page } from "playwright";
import * as vscode from "vscode";
import { createDocument, openDocument } from "./scenario-document.ts";
import { clearVscodeMessages, editorFrame, untilEqual, vscodeMessages } from "./wait.ts";

/** The commands of Ptica that the command palette offers. */
async function palette(page: Page): Promise<string[]> {
  await vscode.commands.executeCommand("workbench.action.quickOpen", ">Ptica: ");
  const widget = page.locator(".quick-input-widget");
  await widget.getByRole("option").first().waitFor();
  const titles = await widget.getByRole("option").evaluateAll((rows) => rows.map((row) => row.getAttribute("aria-label") ?? ""));
  await page.keyboard.press("Escape");
  await widget.waitFor({ state: "hidden" });
  return titles.flatMap((title) => /^Ptica: ([^,]*)/.exec(title)?.[1] ?? []).toSorted();
}

/** The names of the items of Ptica in the menu of an entry of the explorer. */
async function explorerMenu(page: Page, entry: string): Promise<string[]> {
  await page.locator(".explorer-folders-view").getByRole("treeitem", { name: entry, exact: true }).click({ button: "right" });
  const menu = page.locator(".monaco-menu").last();
  await menu.getByRole("menuitem").first().waitFor();
  const names = await menu
    .getByRole("menuitem")
    .evaluateAll((items) => items.map((item) => item.getAttribute("aria-label") ?? item.textContent ?? ""));
  await page.keyboard.press("Escape");
  await menu.waitFor({ state: "hidden" });
  return names.filter((name) => /New Slide Document|Import PPTX|PPTX|Ptica/.test(name));
}

/** The commands show where they can work, and the key list opens with the key that VS Code gives its command. */
export async function checkCommands(root: vscode.Uri, browser: Browser): Promise<void> {
  const folder = vscode.Uri.joinPath(root, "commands");
  const uri = vscode.Uri.joinPath(folder, "keys.ptica");
  await vscode.commands.executeCommand("workbench.action.closeAllEditors");
  const page = browser.contexts()[0]!.pages()[0]!;
  const always = ["Create Slide Project", "Import PPTX", "New Slide Document", "Open in Slide Editor", "Set Up AI Integration"];
  const forDocument = ["Choose Export Format", "Export PPTX", "Export Slide Document", "Show Keyboard Shortcuts of the Slide Editor"];
  await untilEqual(() => palette(page), always, "Without an open document the palette offers none of the commands that need one");
  await createDocument(uri);
  await openDocument(uri);
  const frame = await editorFrame(browser, "keys");
  await untilEqual(() => palette(page), [...always, ...forDocument].toSorted(), "An open document has its commands in the palette");

  const list = frame.getByRole("dialog", { name: "キーの一覧", exact: true });
  const opened = () => list.count();
  const press = async (expected: number, message: string) => {
    await page.keyboard.press("ControlOrMeta+/");
    await untilEqual(opened, expected, message);
  };
  await frame.locator(".pg-canvas").focus();
  await press(1, "The key opens the list from the canvas");
  assert.match((await list.textContent())!, /保存/);
  await press(0, "The key closes the list");
  await page.keyboard.press("ControlOrMeta+f");
  await frame.getByLabel("検索する文字").fill("a");
  await press(1, "The key opens the list from a field");
  await page.keyboard.press("Escape");
  await untilEqual(opened, 0, "Escape closes the list");
  // A command that fails tells of it in the editor that it works on.
  const target = vscode.Uri.joinPath(folder, "locked.pptx");
  await vscode.workspace.fs.writeFile(target, new Uint8Array());
  await chmod(target.fsPath, 0o444);
  await clearVscodeMessages();
  await vscode.commands.executeCommand("ptica.exportPptx", target);
  const failure = frame.locator(".pg-notice-error");
  await untilEqual(
    () => failure.locator(".pg-notice-text").allTextContents(),
    ["PPTX を書き出せませんでした。ファイルの権限を確かめてから、もう一度試してください。"],
    "An export from the palette that fails tells of it in the editor",
  );
  assert.deepEqual(await vscodeMessages(browser), [], "VS Code tells nothing beside the editor");
  await failure.getByRole("button", { name: "閉じる" }).click();
  await untilEqual(() => failure.count(), 0, "The person closes the notice");

  await frame.getByRole("button", { name: "キーの一覧", exact: true }).click();
  await untilEqual(opened, 1, "The button in the footer opens the list");
  await page.keyboard.press("Escape");

  await vscode.workspace.fs.writeFile(vscode.Uri.joinPath(folder, "source.PPTX"), new Uint8Array());
  await vscode.commands.executeCommand("revealInExplorer", vscode.Uri.joinPath(folder, "source.PPTX"));
  assert.deepEqual(await explorerMenu(page, "commands"), ["New Slide Document"]);
  assert.deepEqual(await explorerMenu(page, "source.PPTX"), ["Import PPTX"]);
  assert.deepEqual(await explorerMenu(page, "keys.ptica"), []);
  await vscode.commands.executeCommand("workbench.action.closeAllEditors");
  await untilEqual(() => palette(page), always, "Closing the last document takes its commands out of the palette");
  console.log("VS Code: the commands show where they work, and the key list opens with its key");
}
