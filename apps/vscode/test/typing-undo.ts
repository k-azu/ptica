import assert from "node:assert/strict";
import { getTextBody } from "@ptica/extension-office/app-api";
import { saveDocument } from "@ptica/extension-office/document";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextRun,
} from "@ptica/extension-office/model";
import type { Browser, Frame } from "playwright";
import * as vscode from "vscode";
import { ScenarioDocument, testApi } from "./scenario-document.ts";

const ELEMENT = "typing-undo-text";
const sleep = (ms: number) => new Promise<void>((resolve) => setTimeout(resolve, ms));

/**
 * The view sends typing to the extension in as many calls as the timing of its calls gives, and VS Code made one undo step
 * of each call. So one undo removed a word, a part of it or a single character. Typing that the view's editor merges into
 * one step is one step in VS Code too, and a save ends it, since VS Code moves its save point past the steps it knows of.
 */
export async function checkTypingUndo(root: vscode.Uri, browser: Browser): Promise<void> {
  const api = await testApi();
  const uri = vscode.Uri.joinPath(root, "typing-undo", "deck.ptica");
  const deck = createEmptyDeck();
  const shape = createShape(ELEMENT, "rect", createFrame(500000, 500000, 6000000, 1000000));
  shape.text = createTextBody([createParagraph([createTextRun("Start")])]);
  deck.slides = [createSlide("slide-1", [shape])];
  await vscode.workspace.fs.createDirectory(vscode.Uri.joinPath(uri, ".."));
  await vscode.workspace.fs.writeFile(uri, saveDocument(deck, {}));
  await vscode.commands.executeCommand("vscode.openWith", uri, "ptica.archive");
  for (let i = 0; i < 100 && !api.document(uri); i++) await sleep(100);
  const doc = new ScenarioDocument(api, uri);
  let frame: Frame | undefined;
  for (let i = 0; i < 100 && !frame; i++) {
    for (const context of browser.contexts())
      for (const page of context.pages())
        for (const candidate of page.frames())
          if (
            await candidate
              .locator(`.pg-canvas [data-element-id="${ELEMENT}"]`)
              .count()
              .catch(() => 0)
          )
            frame = candidate;
    if (!frame) await sleep(100);
  }
  assert.ok(frame, "the view of the document opens");
  const keyboard = frame.page().keyboard;
  const tab = () =>
    vscode.window.tabGroups.all
      .flatMap((group) => group.tabs)
      .find(({ input }) => input instanceof vscode.TabInputCustom && input.uri.toString() === uri.toString());
  const text = () =>
    getTextBody(doc.deck, ELEMENT)
      .paragraphs.flatMap((paragraph) => paragraph.inlines.map((inline) => (inline.type === "text" ? inline.text : "")))
      .join("");
  const waitForText = async (expected: string, message: string) => {
    for (let i = 0; i < 50 && text() !== expected; i++) await sleep(50);
    assert.equal(text(), expected, message);
  };
  const edit = async () => {
    if (await frame.locator('[contenteditable="true"]').count()) await keyboard.press("Escape");
    await frame.locator(`.pg-canvas [data-element-id="${ELEMENT}"]`).first().dblclick();
    await frame.locator('[contenteditable="true"]').waitFor();
    await keyboard.press("Control+End");
  };
  // Each character reaches the extension before the next is typed, so that each is a call of its own.
  const typeInCalls = async (characters: string) => {
    for (const character of characters) {
      const before = text();
      await keyboard.type(character);
      await waitForText(before + character, "the extension gets each character");
    }
  };

  await edit();
  await typeInCalls("abc");
  await keyboard.press("Control+z");
  await waitForText("Start", "one undo removes the typing that the extension got in several calls");
  // A second undo would have nothing of the typing left to remove.
  await sleep(300);
  assert.equal(text(), "Start");
  await keyboard.press("Control+Shift+z");
  await waitForText("Startabc", "one redo restores all of the typing");

  // A save ends the step. The typing after it is a step of its own, whose undo returns to the saved version.
  await edit();
  await typeInCalls("de");
  assert.ok(await doc.save());
  await typeInCalls("fg");
  // Typed at once, the characters go in calls whose number depends on the timing.
  await keyboard.type("hi");
  await waitForText("Startabcdefghi", "the extension gets the typing");
  assert.equal(doc.isDirty, true);
  await keyboard.press("Control+z");
  await waitForText("Startabcde", "undo after a save removes only the typing after the save");
  assert.equal(doc.isDirty, false);
  for (let i = 0; i < 100 && tab()?.isDirty !== false; i++) await sleep(20);
  assert.equal(tab()?.isDirty, false, "VS Code shows the saved version as saved");
  await keyboard.press("Control+z");
  await waitForText("Startabc", "the next undo removes the typing before the save");
  assert.equal(doc.isDirty, true);
  await keyboard.press("Control+Shift+z");
  await waitForText("Startabcde", "redo returns to the saved version");
  await keyboard.press("Escape");
  for (let i = 0; i < 100 && tab()?.isDirty !== false; i++) await sleep(20);
  assert.equal(doc.isDirty, false);
  assert.equal(tab()?.isDirty, false);
  await vscode.commands.executeCommand("workbench.action.closeActiveEditor");
  console.log("VS Code: one undo removes typing sent in several calls, and a save ends the step");
}
