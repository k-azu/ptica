import assert from "node:assert/strict";
import { getTextBody } from "@ptica/extension-office/app-api";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextRun,
} from "@ptica/extension-office/model";
import type { Browser } from "playwright";
import * as vscode from "vscode";
import { officeSdk } from "../../../tests/fixtures/office-sdk.ts";
import { openDocument, ScenarioDocument, testApi } from "./scenario-document.ts";
import { editorFrame, keyboardOn, SLIDE, untilEqual } from "./wait.ts";

/**
 * However the person comes back to the tab of a document, the keys work in it: on the control that they left, or else on
 * the slide.
 */
export async function checkKeyboard(root: vscode.Uri, browser: Browser): Promise<void> {
  const uri = vscode.Uri.joinPath(root, "keyboard", "return.ptica");
  const deck = createEmptyDeck();
  const shape = createShape("shape", "rect", createFrame(500000, 500000, 6000000, 1000000));
  shape.text = createTextBody([createParagraph([createTextRun("Start")])]);
  deck.slides = [createSlide("one", [shape])];
  await vscode.workspace.fs.createDirectory(vscode.Uri.joinPath(uri, ".."));
  await vscode.workspace.fs.writeFile(uri, officeSdk.saveDocument(deck, {}));
  await vscode.commands.executeCommand("workbench.action.closeAllEditors");
  await openDocument(uri);
  const frame = await editorFrame(browser, "return");
  const doc = new ScenarioDocument(await testApi(), uri);
  const page = frame.page();
  const tab = page.getByRole("tab", { name: /return\.ptica\b/u });
  const on = (control: string, message: string) => untilEqual(() => keyboardOn(frame), control, message);
  await on(SLIDE, "The slide has the keyboard in a document that opens");

  const other = await vscode.workspace.openTextDocument({ content: "other" });
  const away: Record<string, () => PromiseLike<unknown>> = {
    "another tab": () => vscode.window.showTextDocument(other, { preview: false }),
    "the explorer": () => vscode.commands.executeCommand("workbench.files.action.focusFilesExplorer"),
  };
  const back: Record<string, () => PromiseLike<unknown>> = {
    "the tab": () => tab.click(),
    // VS Code focuses its frame around the editor, and not always the editor after it.
    "the frame of VS Code": async () => {
      await tab.click();
      await on(SLIDE, "The slide has the keyboard");
      await tab.focus();
      await on("nothing in this editor", "The tab has the keyboard");
      const around = await frame.parentFrame()!.frameElement();
      await around.evaluate((node) => (node as HTMLIFrameElement).contentWindow!.focus());
    },
  };
  for (const [from, leave] of Object.entries(away))
    for (const [by, come] of Object.entries(back)) {
      await leave();
      await on("nothing in this editor", `${from} has the keyboard`);
      await come();
      await on(SLIDE, `The slide has the keyboard after ${from} by ${by}`);
    }
  const explorer = away["the explorer"]!;
  const byKey = () => vscode.commands.executeCommand("workbench.action.focusActiveEditorGroup");
  await explorer();
  await byKey();
  await on(SLIDE, "The slide has the keyboard after the key that goes to the editor");

  // A field that the person left has the keyboard again, not the slide, where the next key would edit the selection.
  if ((await frame.locator(".pg-panel-toggle").getAttribute("aria-expanded")) === "false") await frame.locator(".pg-panel-toggle").click();
  await frame.getByRole("tab", { name: "ノート", exact: true }).click();
  const notes = "ノート";
  await frame.getByRole("textbox", { name: notes, exact: true }).fill("ab");
  await explorer();
  await on("nothing in this editor", "The explorer has the keyboard");
  await byKey();
  await on(notes, "The notes have the keyboard again");
  await page.keyboard.type("c");
  await untilEqual(() => doc.deck.slides[0]!.notes, "abc", "The typing goes on in the notes");

  // So has the text that is being edited, with its caret.
  await frame.locator('.pg-canvas .cx-element[data-element-id="shape"]').dblclick();
  await page.keyboard.press("Home");
  await page.keyboard.type("Re");
  await explorer();
  await on("nothing in this editor", "The explorer has the keyboard");
  await tab.click();
  await untilEqual(
    () => frame.evaluate(() => document.activeElement?.matches('[contenteditable="true"]')),
    true,
    "The text has the keyboard",
  );
  await page.keyboard.type("-");
  const text = () => getTextBody(doc.deck, "shape").paragraphs[0]!.inlines.map((inline) => (inline.type === "text" ? inline.text : ""));
  await untilEqual(async () => text().join(""), "Re-Start", "The typing goes on at the caret");

  // A tab that comes up without the person, as for a single click in the explorer, leaves the keyboard there.
  await vscode.window.showTextDocument(other, { preview: false });
  await explorer();
  await vscode.commands.executeCommand("vscode.openWith", uri, "ptica.archive", { preserveFocus: true });
  assert.equal(await keyboardOn(frame), "nothing in this editor");
  await vscode.commands.executeCommand("workbench.action.revertAndCloseActiveEditor");
  await vscode.commands.executeCommand("workbench.action.closeAllEditors");
  console.log("VS Code: the keys work in the tab of a document however the person comes back to it");
}
