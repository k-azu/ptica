import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
} from "@ptica/extension-office/model";
import type { Browser } from "playwright";
import * as vscode from "vscode";
import { officeSdk } from "../../../tests/fixtures/office-sdk.ts";
import { openDocument, ScenarioDocument, testApi } from "./scenario-document.ts";
import { editorFrame, keyboardOn, SLIDE, untilEqual } from "./wait.ts";

/** The keys to search, which VS Code has too, open the search of the document from anywhere in it. */
export async function checkSearching(root: vscode.Uri, browser: Browser): Promise<void> {
  const uri = vscode.Uri.joinPath(root, "searching", "words.ptica");
  const deck = createEmptyDeck();
  const box = createTextBox(
    "box",
    createFrame(500000, 500000, 6000000, 1000000),
    createTextBody([createParagraph([createTextRun("A word")])]),
  );
  deck.slides = [{ ...createSlide("one", [box]), notes: "another word" }];
  await vscode.workspace.fs.createDirectory(vscode.Uri.joinPath(uri, ".."));
  await vscode.workspace.fs.writeFile(uri, officeSdk.saveDocument(deck, {}));
  await vscode.commands.executeCommand("workbench.action.closeAllEditors");
  await openDocument(uri);
  const frame = await editorFrame(browser, "words");
  const doc = new ScenarioDocument(await testApi(), uri);
  const page = frame.page();
  const [query, replacement, notes] = ["検索する文字", "置き換える文字", "発表者ノート本文"] as const;
  const on = (control: string, message: string) => untilEqual(() => keyboardOn(frame), control, message);
  const count = (expected: string, message: string) => untilEqual(() => frame.locator(".pg-find-count").textContent(), expected, message);

  await on(SLIDE, "The slide has the keyboard");
  await page.keyboard.press("ControlOrMeta+f");
  await on(query, "Ctrl+F opens the search from the slide");
  await page.keyboard.type("word");
  await count("1 / 2", "The search finds the text and the notes");
  await page.keyboard.press("Enter");
  await count("2 / 2", "Enter goes to the match in the notes");
  await page.keyboard.press("Escape");
  await on(notes, "The notes have the keyboard after a match in them");
  await page.keyboard.press("ControlOrMeta+h");
  await on(query, "Ctrl+H opens the search from the notes");
  await page.keyboard.press("ControlOrMeta+h");
  await on(replacement, "Ctrl+H goes on to the replacement");
  await page.keyboard.type("name");
  await frame.getByRole("button", { name: "すべて置換", exact: true }).click();
  await untilEqual(() => doc.deck.slides[0]!.notes, "another name", "The replacement reaches the document");
  await vscode.commands.executeCommand("undo");
  await untilEqual(() => doc.deck, deck, "One undo of VS Code takes all of it back");
  await vscode.commands.executeCommand("workbench.action.closeAllEditors");
  console.log("VS Code: the keys to search open the search of the document");
}
