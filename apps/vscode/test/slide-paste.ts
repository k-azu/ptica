import assert from "node:assert/strict";
import { addSlide, createDeck, createFrame, createImage, type Deck, Editor } from "@ptica/extension-office/model";
import type { Browser } from "playwright";
import * as vscode from "vscode";
import { officeSdk } from "../../../tests/fixtures/office-sdk.ts";
import { openDocument, ScenarioDocument, savedDocument, testApi } from "./scenario-document.ts";
import { editorFrame, until, untilEqual } from "./wait.ts";

const PNG = Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg==", "base64");

function documentWith(slideIds: string[], change: (deck: Deck) => void = () => {}): Deck {
  const deck = createDeck();
  change(deck);
  const editor = new Editor(deck);
  for (const [i, id] of slideIds.entries()) editor.transact({ operations: addSlide(editor.deck, id, i) });
  return editor.deck;
}

/**
 * Slides pass from the view of one document to that of another through the clipboard of the system, with their master and
 * its image. What the person then says about their look is one step of undo with the paste, also in VS Code.
 */
export async function checkSlidePaste(root: vscode.Uri, browser: Browser): Promise<void> {
  const api = await testApi();
  const folder = vscode.Uri.joinPath(root, "slide-paste");
  await vscode.workspace.fs.createDirectory(folder);
  const [from, to] = [vscode.Uri.joinPath(folder, "paste-from.ptica"), vscode.Uri.joinPath(folder, "paste-to.ptica")];
  const source = documentWith(["a", "b"], (deck) => {
    deck.slideSize = { cx: 9144000, cy: 6858000 };
    deck.assets = [{ id: "logo", kind: "image", uri: "asset:logo", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 }];
    const master = deck.masters![0]!;
    master.name = "Another master";
    master.elements.push(createImage("master-logo", "logo", createFrame(0, 0, 500000, 500000)));
  });
  await vscode.workspace.fs.writeFile(from, officeSdk.saveDocument(source, { logo: PNG }));
  await vscode.workspace.fs.writeFile(to, officeSdk.saveDocument(documentWith(["one", "two"]), {}));
  const open = async (uri: vscode.Uri, title: string) => {
    await openDocument(uri);
    const frame = await editorFrame(browser, title);
    const toggle = frame.locator(".pg-slides-toggle");
    if ((await toggle.getAttribute("aria-expanded")) === "false") await toggle.click();
    await frame.locator(".pg-thumb").first().click();
    return frame;
  };

  const first = await open(from, "paste-from");
  await first.page().keyboard.press("ControlOrMeta+a");
  await vscode.env.clipboard.writeText("");
  await first.page().keyboard.press("ControlOrMeta+c");
  await until(() => vscode.env.clipboard.readText(), "The copied slides reach the clipboard");

  const second = await open(to, "paste-to");
  const doc = new ScenarioDocument(api, to);
  const before = doc.getText();
  await second.page().keyboard.press("ControlOrMeta+v");
  const masters = () => doc.deck.masters!.map(({ name }) => name);
  const slides = () => doc.deck.slides.length;
  await untilEqual(slides, 4, "The pasted slides reach the document");
  assert.equal(masters().at(-1), "Another master");
  assert.equal(doc.deck.assets.length, 1);

  // Two choices, one right after the other, so that the second can wait for the call of the first.
  const bar = second.getByRole("group", { name: "貼り付け方", exact: true });
  await bar.getByRole("radio", { name: "この文書に合わせる", exact: true }).click();
  await bar.getByRole("radio", { name: "端まで広げる", exact: true }).click();
  await bar.getByRole("radio", { name: "元の見た目のまま", exact: true }).click();
  await bar.getByRole("radio", { name: "この文書に合わせる", exact: true }).click();
  await untilEqual(
    () => [masters().length, slides(), doc.deck.assets.length],
    [1, 4, 0],
    "The pasted slides take the look of the document",
  );
  assert.equal(await bar.getByRole("radio", { name: "端まで広げる", exact: true }).getAttribute("aria-checked"), "true");
  await bar.getByRole("radio", { name: "元の見た目のまま", exact: true }).click();
  await untilEqual(() => [masters().length, slides(), doc.deck.assets.length], [2, 4, 1], "The pasted slides keep their own look");
  const pasted = doc.getText();

  await vscode.commands.executeCommand("undo");
  await untilEqual(() => doc.getText(), before, "One undo takes back the slides and all that was said about them");
  await bar.waitFor({ state: "detached" });
  await vscode.commands.executeCommand("redo");
  await untilEqual(() => doc.getText(), pasted, "Redo brings the slides back as they were last");
  assert.ok(await doc.save());
  const { deck, images } = await savedDocument(to);
  assert.deepEqual([deck.slides.length, Buffer.from(images[deck.assets[0]!.id]!).equals(PNG)], [4, true]);
  console.log("VS Code: slides of another document, how they look here, and one undo of both pass");
}
