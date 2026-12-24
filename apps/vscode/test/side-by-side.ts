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
import type { Browser, Frame } from "playwright";
import * as vscode from "vscode";
import { loadDocument, officeSdk } from "../../../tests/fixtures/office-sdk.ts";
import { openDocument, ScenarioDocument, testApi } from "./scenario-document.ts";
import { editorFrame, until, untilEqual } from "./wait.ts";

/**
 * The person has one document open in two tabs side by side, such as to write on one slide while they look at another.
 * Both show and edit the same document, with one undo stack, and each keeps the slide that it shows.
 */
export async function checkSideBySide(root: vscode.Uri, browser: Browser): Promise<void> {
  const api = await testApi();
  const uri = vscode.Uri.joinPath(root, "side-by-side", "split.ptica");
  const deck = createEmptyDeck();
  deck.slides = ["first", "second"].map((id) => {
    const shape = createShape(id, "rect", createFrame(500000, 500000, 6000000, 1000000));
    shape.text = createTextBody([createParagraph([createTextRun("Start")])]);
    return createSlide(`slide-${id}`, [shape]);
  });
  await vscode.workspace.fs.createDirectory(vscode.Uri.joinPath(uri, ".."));
  await vscode.workspace.fs.writeFile(uri, officeSdk.saveDocument(deck, {}));
  await vscode.commands.executeCommand("workbench.action.closeAllEditors");
  await openDocument(uri);
  const doc = new ScenarioDocument(api, uri);
  const left = await editorFrame(browser, "split");
  await vscode.commands.executeCommand("workbench.action.splitEditorRight");
  let right!: Frame;
  await until(async () => {
    right = await editorFrame(browser, "split");
    return right !== left && (await right.locator(".pg-canvas .cx-slide").count()) > 0;
  }, "The document opens in a second tab beside the first");
  const tabs = () =>
    vscode.window.tabGroups.all
      .flatMap((group) => group.tabs)
      .filter(({ input }) => input instanceof vscode.TabInputCustom && input.uri.toString() === uri.toString());
  assert.equal(tabs().length, 2);

  const current = async (frame: Frame) => frame.locator(".pg-slide-marker[aria-current=true]").getAttribute("data-slide-id");
  const drawn = (frame: Frame, id: string) => frame.locator(`.pg-canvas .cx-element[data-element-id="${id}"]`);
  const text = (id: string) =>
    getTextBody(doc.deck, id)
      .paragraphs.flatMap((paragraph) => paragraph.inlines.map((inline) => (inline.type === "text" ? inline.text : "")))
      .join("");
  const { keyboard } = left.page();
  const type = async (frame: Frame, id: string, input: string) => {
    await drawn(frame, id).dblclick();
    await keyboard.press("End");
    await keyboard.type(input);
  };
  // Each view keeps its own slide.
  await right.locator(".pg-canvas").click({ position: { x: 4, y: 4 } });
  await keyboard.press("PageDown");
  await untilEqual(() => current(right), "slide-second", "the second view shows the second slide");
  assert.equal(await current(left), "slide-first");

  // An edit in one view shows in the other, whose slide list has the first slide too, and both can edit in turn. The
  // first view still edits its text then, and leaves the keyboard to the second one when it draws the slide again.
  const thumb = (frame: Frame, index: number) => frame.locator(".pg-thumb").nth(index).textContent();
  await type(left, "first", " left");
  await until(async () => (await thumb(right, 0))?.includes("Start left"), "the second view has the text of the first");
  await type(right, "second", " right");
  await until(() => text("second") === "Start right", "the document has the typing of the second view");
  await until(async () => (await thumb(left, 1))?.includes("Start right"), "the first view has the text of the second");
  assert.deepEqual([text("first"), text("second")], ["Start left", "Start right"]);
  await untilEqual(() => tabs().map((tab) => tab.isDirty), [true, true], "both tabs show the edits as unsaved");

  // One undo stack: the first view takes back what the second one wrote, and stays where the person works.
  await keyboard.press("Escape");
  await drawn(left, "first").click({ force: true });
  await until(() => tabs()[0]?.isActive && vscode.window.tabGroups.activeTabGroup.tabs.includes(tabs()[0]!), "the first tab is in use");
  await vscode.commands.executeCommand("undo");
  await until(() => text("second") !== "Start right", "undo in the first view takes back the typing of the second");
  await until(async () => !(await drawn(right, "second").textContent())?.includes("right"), "the second view shows the undo");
  await vscode.commands.executeCommand("redo");
  await untilEqual(() => text("second"), "Start right", "redo brings the typing back");
  assert.equal(await current(right), "slide-second", "the other view keeps its slide");

  // What a command made shows where the person works.
  const pptx = vscode.Uri.joinPath(uri, "..", "split.pptx");
  await vscode.commands.executeCommand("ptica.exportPptx", pptx);
  await left.locator(".pg-notice, dialog[open]").first().waitFor();
  assert.equal(await right.locator(".pg-notice, dialog[open]").count(), 0, "the other view tells of nothing");

  // A view that closes leaves the document to the other one, with its unsaved edits.
  assert.ok(await vscode.window.tabGroups.close(vscode.window.tabGroups.activeTabGroup.activeTab!));
  await untilEqual(() => tabs().map((tab) => tab.isDirty), [true], "one tab stays, with the edits unsaved");
  await type(right, "second", " alone");
  await until(() => text("second").includes("alone"), "the view that stays goes on editing");

  // A change that arrives while the person types in another part of VS Code, as an agent makes one, leaves them there.
  await vscode.commands.executeCommand("workbench.action.quickOpen");
  const elsewhere = keyboard.type("typed elsewhere", { delay: 40 });
  const changed = doc.deck;
  changed.slides[0]!.notes = "By an agent";
  const element = changed.slides[1]!.elements[0]!;
  element.frame.x += 100000;
  doc.replace(changed);
  await elsewhere;
  assert.equal(await right.page().locator(".quick-input-widget input").first().inputValue(), "typed elsewhere");
  await keyboard.press("Escape");
  await drawn(right, "second").click({ force: true });
  await keyboard.press("Escape");
  await vscode.commands.executeCommand("workbench.action.files.save");
  await untilEqual(() => [doc.isDirty, tabs()[0]?.isDirty], [false, false], "the save takes all edits");
  const saved = JSON.stringify(loadDocument(await vscode.workspace.fs.readFile(uri)).deck.slides);
  assert.ok(saved.includes("Start left") && saved.includes("alone"));
  await vscode.commands.executeCommand("workbench.action.closeAllEditors");
  await until(() => !api.document(uri), "the document closes with its last view");
  console.log("VS Code: a document open in two tabs shows an edit of one in the other, and each keeps its own slide");
}
