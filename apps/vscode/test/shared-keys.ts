import assert from "node:assert/strict";
import { getTextBody } from "@ptica/extension-office/app-api";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
} from "@ptica/extension-office/model";
import type { Browser } from "playwright";
import * as vscode from "vscode";
import { officeSdk } from "../../../tests/fixtures/office-sdk.ts";
import { openDocument, ScenarioDocument, testApi } from "./scenario-document.ts";
import { editorFrame, keyboardOn, SLIDE, sleep, untilEqual } from "./wait.ts";

/** A key that both Ptica and VS Code have is Ptica's while it does something in the document, and else VS Code's. */
export async function checkSharedKeys(root: vscode.Uri, browser: Browser): Promise<void> {
  const uri = vscode.Uri.joinPath(root, "keys", "shared.ptica");
  const deck = createEmptyDeck();
  const box = createTextBox("box", createFrame(500000, 500000, 6000000, 1000000), createTextBody([createParagraph([createTextRun("字")])]));
  const line = createShape("line", "line", createFrame(500000, 3000000, 3000000, 1000000));
  deck.slides = [createSlide("one", [box, line])];
  await vscode.workspace.fs.createDirectory(vscode.Uri.joinPath(uri, ".."));
  await vscode.workspace.fs.writeFile(uri, officeSdk.saveDocument(deck, {}));
  await vscode.commands.executeCommand("workbench.action.closeAllEditors");
  await openDocument(uri);
  const frame = await editorFrame(browser, "shared");
  const api = await testApi();
  const doc = new ScenarioDocument(api, uri);
  const page = frame.page();
  const sideBar = page.locator(".part.sidebar");
  const goToLine = page.locator(".quick-input-widget input");
  const keys = frame.getByRole("dialog", { name: "キーの一覧", exact: true });
  const press = (key: string) => page.keyboard.press(key);
  const sideBarShows = (shows: boolean, message: string) => untilEqual(() => sideBar.isVisible(), shows, message);
  /** VS Code hears a moment after the page who has the keyboard. It runs commands in their order, so this one comes after. */
  const vscodeKnows = async (focused: boolean) => {
    await untilEqual(() => api.focused(), focused, "The extension hears who has the keyboard");
    await vscode.commands.executeCommand("setContext", "ptica.scenario", focused);
  };
  const bold = () => {
    const [inline] = getTextBody(doc.deck, "box").paragraphs[0]!.inlines;
    return inline!.type === "text" && inline!.style.bold;
  };
  const select = async (...ids: string[]) => {
    await untilEqual(() => keyboardOn(frame), SLIDE, "The slide has the keyboard");
    await press("Escape");
    await press("Escape");
    for (const id of ids) {
      await press("Tab");
      await frame.locator(`.cx-handles[data-element-id="${id}"]`).waitFor();
    }
  };
  await vscode.commands.executeCommand("workbench.view.explorer");
  await sideBarShows(true, "The side bar of VS Code shows");
  await vscode.commands.executeCommand("workbench.action.focusActiveEditorGroup");

  // Ctrl+B: bold where there is text, and the side bar of VS Code where there is none.
  await select("box");
  await press("ControlOrMeta+b");
  await untilEqual(async () => bold(), true, "Ctrl+B makes the text bold");
  await sleep(300);
  assert.equal(await sideBar.isVisible(), true, "VS Code does not get the key that Ptica used");
  await select("box", "line");
  await press("ControlOrMeta+b");
  await sideBarShows(false, "With a line, Ctrl+B is VS Code's");
  await select();
  await press("ControlOrMeta+b");
  await sideBarShows(true, "So it is with nothing selected");
  await press("ControlOrMeta+f");
  await untilEqual(() => keyboardOn(frame), "検索する文字", "The search opens");
  await press("ControlOrMeta+b");
  await sideBarShows(false, "So it is in the search box");
  await press("Escape");

  // Ctrl+G: a group of what is selected, and the line of VS Code with nothing selected.
  await select();
  await press("ControlOrMeta+g");
  await goToLine.waitFor();
  await press("Escape");
  await goToLine.waitFor({ state: "hidden" });
  await untilEqual(() => keyboardOn(frame), SLIDE, "The slide has the keyboard again");
  await press("ControlOrMeta+a");
  await press("ControlOrMeta+g");
  await untilEqual(async () => doc.deck.slides[0]!.elements.map(({ type }) => type), ["group"], "Ctrl+G makes a group");
  assert.equal(await goToLine.isVisible(), false, "VS Code does not get the key that Ptica used");

  // Ctrl+Z beside a check box takes back the group, and VS Code does not take back the step before it too.
  const flip = "左右に反転";
  await frame.locator(".pg-inspector").getByLabel(flip, { exact: true }).focus();
  await untilEqual(() => keyboardOn(frame), flip, "The check box has the keyboard");
  await press("ControlOrMeta+z");
  await untilEqual(async () => doc.deck.slides[0]!.elements.map(({ id }) => id), ["box", "line"], "Ctrl+Z takes back the group");
  await sleep(300);
  assert.equal(bold(), true, "One press is one step");
  await press("ControlOrMeta+Shift+z");
  await untilEqual(async () => doc.deck.slides[0]!.elements.map(({ type }) => type), ["group"], "The group is there again");
  await frame.locator(".pg-canvas").focus();

  // F6 goes round the areas of the editor and back to the slide, and not to the next part of VS Code.
  const visited: string[] = [];
  do {
    await press("F6");
    visited.push(await keyboardOn(frame));
  } while (visited.at(-1) !== SLIDE && visited.length < 6);
  await sleep(300);
  assert.equal(await keyboardOn(frame), SLIDE, `F6 comes back to the slide: ${visited.join(", ")}`);
  assert.ok(visited.length > 3 && !visited.includes("nothing in this editor"), `F6 stays in the editor: ${visited.join(", ")}`);

  // The key of the extension itself works in the document alone.
  await press("ControlOrMeta+/");
  await keys.waitFor();
  await press("Escape");
  await keys.waitFor({ state: "hidden" });
  await vscode.commands.executeCommand("workbench.view.explorer");
  await vscode.commands.executeCommand("workbench.files.action.focusFilesExplorer");
  await untilEqual(() => keyboardOn(frame), "nothing in this editor", "The explorer has the keyboard");
  await vscodeKnows(false);
  await press("ControlOrMeta+/");
  await sleep(500);
  assert.equal(await keys.isVisible(), false, "Ctrl+/ in the explorer does not open the keys of the document");
  await vscode.commands.executeCommand("workbench.action.focusActiveEditorGroup");
  await untilEqual(() => keyboardOn(frame), SLIDE, "The slide has the keyboard again");
  await vscodeKnows(true);
  await press("ControlOrMeta+/");
  await keys.waitFor();
  await press("Escape");
  await vscode.commands.executeCommand("workbench.action.closeAllEditors");
  console.log("VS Code: Ptica takes a key that VS Code has too only while it does something with it");
}
