import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { createEmptyDeck, createSlide } from "@ptica/extension-office/model";
import type { Browser, Frame } from "playwright";
import * as vscode from "vscode";
import { loadDocument, officeSdk } from "../../../tests/fixtures/office-sdk.ts";
import { bridgeRequest } from "../src/bridge.ts";
import { createDocument, openDocument, ScenarioDocument, testApi } from "./scenario-document.ts";
import { clearVscodeMessages, editorFrame, findFrame, hasElement, until, untilEqual, vscodeMessages } from "./wait.ts";

/** Where the person was in a document comes back in a tab opened later, and the frame that shows first has the panels so. */
export async function checkPlace(root: vscode.Uri, browser: Browser): Promise<void> {
  const uri = vscode.Uri.joinPath(root, "place", "Place.ptica");
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("one"), createSlide("two"), createSlide("three"));
  await vscode.workspace.fs.createDirectory(vscode.Uri.joinPath(uri, ".."));
  await vscode.workspace.fs.writeFile(uri, officeSdk.saveDocument(deck, {}));
  await openDocument(uri);
  let frame = await editorFrame(browser, "Place");
  const zoom = () => frame.getByLabel("表示倍率", { exact: true });
  const panel = () => frame.locator(".pg-panel-toggle");
  if ((await panel().getAttribute("aria-expanded")) === "false") await panel().click();
  await frame.getByRole("tab", { name: "ノート", exact: true }).click();
  await panel().click();
  await zoom().selectOption("2");
  await frame.locator(".pg-canvas").focus();
  await frame.page().keyboard.press("PageDown");
  const marker = '.pg-slide-marker[aria-current="true"]';
  await untilEqual(() => frame.locator(marker).getAttribute("data-slide-id"), "two", "the second slide shows");
  assert.equal(new ScenarioDocument(await testApi(), uri).isDirty, false, "Where the person is does not change the document");
  await vscode.commands.executeCommand("workbench.action.closeAllEditors");
  await openDocument(uri);
  frame = await editorFrame(browser, "Place");
  assert.equal(await frame.locator(marker).getAttribute("data-slide-id"), "two");
  assert.equal(await zoom().inputValue(), "2");
  assert.equal(await panel().getAttribute("aria-expanded"), "false");
  await panel().click();
  assert.equal(await frame.locator('.pg-tab[aria-selected="true"]').textContent(), "ノート");
  await vscode.commands.executeCommand("workbench.action.closeAllEditors");
  console.log("VS Code: a document opens again at its slide, zoom, tab and panels");
}

/**
 * A document that does not open says why and offers what helps, in place of the error page of VS Code: another try, and
 * the version of the last commit. It opens by itself once its file is in order.
 */
export async function checkOpening(root: vscode.Uri, browser: Browser): Promise<void> {
  const api = await testApi();
  const folder = vscode.Uri.joinPath(root, "opening");
  const uri = vscode.Uri.joinPath(folder, "cut.ptica");
  await createDocument(uri);
  const whole = await vscode.workspace.fs.readFile(uri);
  await vscode.commands.executeCommand("workbench.action.closeAllEditors");
  const git = (...args: string[]) =>
    execFileSync("git", ["-c", "user.name=test", "-c", "user.email=test@example.com", ...args], { cwd: folder.fsPath });
  git("init", "--quiet");
  git("add", "cut.ptica");
  git("commit", "--quiet", "-m", "slides");
  const gitExtension = await vscode.extensions.getExtension("vscode.git")!.activate();
  await gitExtension.getAPI(1).openRepository(folder);

  const cut = whole.slice(0, whole.length / 2);
  await vscode.workspace.fs.writeFile(uri, cut);
  await clearVscodeMessages();
  await vscode.commands.executeCommand("vscode.openWith", uri, "ptica.archive");
  const unopened = () =>
    findFrame(browser, hasElement(".pg-page-message .pg-page-title"), "the editor says that the document does not open");
  let page: Frame = await unopened();
  const text = () => page.locator(".pg-page-message > p").allTextContents();
  assert.deepEqual(await text(), [
    "この文書を開けませんでした",
    "ファイルが途中で切れているか、壊れています。保存し直したものか、Git の前の版を使ってください。",
  ]);
  const button = (name: string) => page.getByRole("button", { name, exact: true });
  await button("詳しい記録").waitFor();
  const messages = await vscodeMessages(browser);
  assert.deepEqual(messages, [], `VS Code tells nothing beside the editor, not: ${messages.join(" / ")}`);
  // An agent learns the reason too.
  await assert.rejects(
    () => bridgeRequest(root.fsPath, "/call", { name: "open_document", arguments: { document: uri.toString() } }),
    /Could not open the slide document\. The ZIP/,
  );
  await button("もう一度開く").click();
  await until(async () => (await text()).length === 2, "the file is still cut, so the page comes back");

  // The document of the last commit opens in its place. The file stays as it is until the person saves.
  await button("Git の前の版を開く").click();
  await until(() => api.document(uri), "the version of the last commit opens");
  await (await editorFrame(browser, "cut")).locator(".pg-canvas .cx-slide").waitFor();
  const tabDirty = () => vscode.window.tabGroups.activeTabGroup.activeTab?.isDirty;
  await until(tabDirty, "VS Code shows the version of Git as unsaved");
  assert.deepEqual(await vscode.workspace.fs.readFile(uri), cut);
  await vscode.commands.executeCommand("workbench.action.files.save");
  await untilEqual(() => tabDirty(), false, "the save writes the version of Git");
  assert.equal(loadDocument(await vscode.workspace.fs.readFile(uri)).deck.slides.length, 1);
  await vscode.commands.executeCommand("workbench.action.closeAllEditors");

  // The file comes right by itself, such as after a checkout.
  await vscode.workspace.fs.writeFile(uri, cut);
  await vscode.commands.executeCommand("vscode.openWith", uri, "ptica.archive");
  page = await unopened();
  await vscode.workspace.fs.writeFile(uri, whole);
  await until(() => api.document(uri), "the document opens once its file is whole");
  await (await editorFrame(browser, "cut")).locator(".pg-canvas .cx-slide").waitFor();

  // A document without slides offers to add one.
  const empty = vscode.Uri.joinPath(folder, "empty.ptica");
  await vscode.workspace.fs.writeFile(empty, officeSdk.saveDocument(createEmptyDeck(), {}));
  await openDocument(empty);
  const frame = await editorFrame(browser, "empty");
  await frame.locator(".pg-page-message").getByRole("button", { name: "スライドを追加" }).click();
  await untilEqual(() => new ScenarioDocument(api, empty).deck.slides.length, 1, "the document has a slide");
  await frame.locator(".pg-page-message").waitFor({ state: "hidden" });
  await vscode.commands.executeCommand("workbench.action.revertAndCloseActiveEditor");
  await vscode.commands.executeCommand("workbench.action.closeAllEditors");
  console.log("VS Code: a document that does not open says why, offers the version of Git, and opens once its file is whole");
}
