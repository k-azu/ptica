import assert from "node:assert/strict";
import { readdir, readFile } from "node:fs/promises";
import { join } from "node:path";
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
import { loadDocument, officeSdk } from "../../../tests/fixtures/office-sdk.ts";
import { ScenarioDocument, testApi } from "./scenario-document.ts";
import { findFrame, hasElement, sleep, until, untilEqual } from "./wait.ts";

const ELEMENT = "typing-undo-text";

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
  await vscode.workspace.fs.writeFile(uri, officeSdk.saveDocument(deck, {}));
  await vscode.commands.executeCommand("vscode.openWith", uri, "ptica.archive");
  await until(() => api.document(uri), "the extension opens the document");
  const doc = new ScenarioDocument(api, uri);
  const frame = await findFrame(browser, hasElement(`.pg-canvas [data-element-id="${ELEMENT}"]`), "the view of the document opens");
  const keyboard = frame.page().keyboard;
  const tab = () =>
    vscode.window.tabGroups.all
      .flatMap((group) => group.tabs)
      .find(({ input }) => input instanceof vscode.TabInputCustom && input.uri.toString() === uri.toString());
  const text = () =>
    getTextBody(doc.deck, ELEMENT)
      .paragraphs.flatMap((paragraph) => paragraph.inlines.map((inline) => (inline.type === "text" ? inline.text : "")))
      .join("");
  /** The text of the slides in the backups that VS Code keeps. */
  const backedUp = async () => {
    const folder = process.env.PTICA_USER_DATA!;
    const files = await readdir(folder, { recursive: true, withFileTypes: true });
    const texts = files
      .filter((file) => file.isFile() && file.parentPath.includes("ptica.ptica-vscode"))
      .map(async (file) => {
        try {
          return JSON.stringify(loadDocument(await readFile(join(file.parentPath, file.name))).deck.slides);
        } catch {
          return "";
        }
      });
    return (await Promise.all(texts)).join("\n");
  };
  const waitForText = (expected: string, message: string) => untilEqual(text, expected, message);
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
  // The check is that the text stays, which a wait on a state cannot show.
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
  await until(() => tab()?.isDirty === false, "VS Code shows the saved version as saved");
  await keyboard.press("Control+z");
  await waitForText("Startabc", "the next undo removes the typing before the save");
  assert.equal(doc.isDirty, true);
  await keyboard.press("Control+Shift+z");
  await waitForText("Startabcde", "redo returns to the saved version");
  await keyboard.press("Escape");
  await until(() => tab()?.isDirty === false, "VS Code shows the version after redo to the save as saved");
  assert.equal(doc.isDirty, false);

  // VS Code backs up unsaved edits for its next start a moment after it hears of one, and takes the backup for current
  // until it hears of the next. It does not hear of typing that joins its last undo step, which was then missing.
  await edit();
  await typeInCalls("x");
  await until(async () => (await backedUp()).includes("Startabcdex"), "VS Code backs up the first typing");
  await typeInCalls("yz");
  await until(async () => (await backedUp()).includes("Startabcdexyz"), "VS Code backs up the typing that joined it");
  await keyboard.press("Control+z");
  await waitForText("Startabcde", "one undo still removes all of the typing");
  await untilEqual(() => [doc.isDirty, tab()?.isDirty], [false, false], "VS Code shows the saved version as saved after a backup");
  await keyboard.press("Escape");

  // VS Code ran its own command for the select-all key a moment later, which selected the first typed characters too, so
  // that the next one replaced them. The rounds vary what the timing gives.
  const notes = frame.getByLabel("発表者ノート本文");
  if (!(await frame.getByRole("tab", { name: "ノート", exact: true }).isVisible())) await frame.locator(".pg-panel-toggle").click();
  await frame.getByRole("tab", { name: "ノート", exact: true }).click();
  for (let round = 0; round < 5; round++) {
    await edit();
    await keyboard.press("Control+a");
    await keyboard.type(`Round ${round}`, { delay: round * 4 });
    await waitForText(`Round ${round}`, "typing right after the select-all key replaces the text and keeps every character");
    await keyboard.press("Escape");
    await notes.click();
    await keyboard.press("Control+a");
    await keyboard.type(`Notes ${round}`, { delay: round * 4 });
    await untilEqual(() => doc.deck.slides[0]!.notes, `Notes ${round}`, "a field of the editor keeps every character too");
  }
  await vscode.commands.executeCommand("workbench.action.closeActiveEditor");
  console.log("VS Code: typing right after the select-all key keeps every character");
  console.log("VS Code: one undo removes typing sent in several calls, and a save ends the step");
}
