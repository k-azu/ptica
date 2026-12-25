import assert from "node:assert/strict";
import { createEmptyDeck, createSlide } from "@ptica/extension-office/model";
import type { Browser } from "playwright";
import * as vscode from "vscode";
import { officeSdk } from "../../../tests/fixtures/office-sdk.ts";
import { openDocument } from "./scenario-document.ts";
import { clearVscodeMessages, editorFrame, keyboardOn, SLIDE, untilEqual, vscodeMessages } from "./wait.ts";

/**
 * A presentation in the tab of VS Code, which lets the page neither fill the screen nor open a window: the keys start it and
 * stay with it, and the notices say what else the person can do.
 */
export async function checkPresenting(root: vscode.Uri, browser: Browser): Promise<void> {
  const uri = vscode.Uri.joinPath(root, "presenting", "show.ptica");
  const deck = createEmptyDeck();
  deck.slides = [createSlide("one", []), createSlide("two", [])];
  await vscode.workspace.fs.createDirectory(vscode.Uri.joinPath(uri, ".."));
  await vscode.workspace.fs.writeFile(uri, officeSdk.saveDocument(deck, {}));
  await vscode.commands.executeCommand("workbench.action.closeAllEditors");
  await openDocument(uri);
  const frame = await editorFrame(browser, "show");
  const page = frame.page();
  const place = frame.locator(".pg-presentation-place");
  const notices = () => frame.locator(".pg-presentation .pg-notice-text").allTextContents();
  await clearVscodeMessages();
  let debugged = false;
  const watch = vscode.debug.onDidStartDebugSession(() => (debugged = true));
  try {
    await untilEqual(() => keyboardOn(frame), SLIDE, "The slide has the keyboard");
    await page.keyboard.press("F5");
    await untilEqual(() => place.allTextContents(), ["1 / 2"], "F5 starts the presentation");
    await untilEqual(
      notices,
      ["全画面にできませんでした。大きく見せるときは、VS Code の「表示」にある全画面表示か Zen Mode を使ってください。"],
      "It says why the slides do not fill the screen",
    );
    for (const key of ["F5", "Shift+F5", "ArrowRight"]) await page.keyboard.press(key);
    await untilEqual(() => place.allTextContents(), ["2 / 2"], "The keys stay with the presentation");
    await page.keyboard.press("Escape");
    await untilEqual(() => keyboardOn(frame), SLIDE, "The slide has the keyboard after the presentation");
    await untilEqual(() => frame.locator(".pg-notice").count(), 0, "The notice goes with the presentation");

    await page.keyboard.press("Alt+F5");
    await untilEqual(() => place.allTextContents(), ["2 / 2"], "Alt+F5 starts the view for the presenter at the slide shown last");
    await frame.getByRole("button", { name: "聞く人の画面を開く", exact: true }).click();
    await untilEqual(
      notices,
      [
        "聞く人の画面を開けませんでした。VS Code の中からは開けません。タブの右クリックで新しいウィンドウにコピーし、そこで「発表」を始めてください。",
      ],
      "It says why the window does not open",
    );
    await frame.getByRole("button", { name: "終わる", exact: true }).click();
    await untilEqual(() => frame.locator(".pg-presentation").count(), 0, "The button ends the presentation");
    assert.equal(debugged, false, "VS Code does not take the keys to debug");
    assert.deepEqual(await vscodeMessages(browser), [], "VS Code tells nothing beside the editor");
  } finally {
    watch.dispose();
  }
  await vscode.commands.executeCommand("workbench.action.closeAllEditors");
  console.log("VS Code: a presentation starts and moves with its keys, and says what VS Code does not let it do");
}
