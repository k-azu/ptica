import assert from "node:assert/strict";
import { getTextBody, locateElement } from "@ptica/extension-office/app-api";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextRun,
  type Deck,
} from "@ptica/extension-office/model";
import type { Browser } from "playwright";
import * as vscode from "vscode";
import { officeSdk } from "../../../tests/fixtures/office-sdk.ts";
import { ScenarioDocument, testApi } from "./scenario-document.ts";
import { findFrame, hasElement, sleep, until, untilEqual } from "./wait.ts";

const text = (value: string) => createTextBody([createParagraph([createTextRun(value)])]);
const plain = (deck: Deck, id: string) =>
  getTextBody(deck, id)
    .paragraphs.flatMap((paragraph) => paragraph.inlines.map((inline) => (inline.type === "text" ? inline.text : "")))
    .join("");

/**
 * The document changes in the extension, as an agent's write does, while the person types and drags in the view. The
 * view was told that its edit came too late, and showed the document without what the person had just typed.
 */
export async function checkConcurrentEdits(root: vscode.Uri, browser: Browser): Promise<void> {
  const api = await testApi();
  const uri = vscode.Uri.joinPath(root, "concurrent-edits", "deck.ptica");
  const deck = createEmptyDeck();
  const box = (id: string, y: number) => createShape(id, "rect", createFrame(500000, y, 5000000, 800000), { text: text(id) });
  deck.slides = [createSlide("slide-1", [box("mine", 500000), box("other", 2500000)])];
  await vscode.workspace.fs.createDirectory(vscode.Uri.joinPath(uri, ".."));
  await vscode.workspace.fs.writeFile(uri, officeSdk.saveDocument(deck, {}));
  await vscode.commands.executeCommand("vscode.openWith", uri, "ptica.archive");
  await until(() => api.document(uri), "the extension opens the document");
  const doc = new ScenarioDocument(api, uri);
  const frame = await findFrame(browser, hasElement('.pg-canvas [data-element-id="mine"]'), "the view of the document opens");
  const { keyboard, mouse } = frame.page();
  let count = 0;
  /** A change of the other shape, which the document takes at once and the view hears of later. */
  const change = () => {
    const next = doc.deck;
    const other = locateElement(next, "other")!.element;
    if (other.type === "shape") other.text = text(`change ${++count}`);
    doc.replace(next);
  };
  /** Changes the document again and again while the person works, and once more after the first change arrived. */
  const during = async (work: () => Promise<void>) => {
    let working = true;
    const changes = (async () => {
      while (working) {
        change();
        await sleep(15);
      }
    })();
    await work();
    working = false;
    await changes;
  };
  const shown = (id: string) =>
    frame
      .locator(`.pg-canvas .cx-element[data-element-id="${id}"]`)
      .first()
      .evaluate((node) => (node.textContent ?? "").replaceAll("\u200b", ""));

  const typing = "The quick brown fox jumps over the lazy dog";
  await frame.locator('.pg-canvas [data-element-id="mine"]').first().dblclick();
  await frame.locator('[contenteditable="true"]').waitFor();
  await keyboard.press("Control+End");
  await during(() => keyboard.type(typing, { delay: 12 }));
  await untilEqual(() => plain(doc.deck, "mine"), `mine${typing}`, "every typed character reaches the document once");
  assert.ok(count > 5, `the document changed ${count} times while the person typed`);
  await untilEqual(() => shown("mine"), `mine${typing}`, "the view shows the typed text");
  await untilEqual(() => shown("other"), `change ${count}`, "the view shows the last change");
  assert.ok(await frame.locator('[contenteditable="true"]').count(), "the person can go on typing");
  await keyboard.press("Escape");

  const notes = "Typed into the notes";
  if (!(await frame.getByRole("tab", { name: "ノート", exact: true }).isVisible()))
    await frame.getByRole("button", { name: "プロパティの表示切替" }).click();
  await frame.getByRole("tab", { name: "ノート", exact: true }).click();
  await frame.getByLabel("発表者ノート本文").click();
  await during(() => keyboard.type(notes, { delay: 12 }));
  await untilEqual(() => doc.deck.slides[0]!.notes, notes, "every character of the notes reaches the document");

  const target = (await frame.locator('.pg-canvas .cx-element[data-element-id="mine"]').first().boundingBox())!;
  const [x, y] = [target.x + 8, target.y + target.height / 2];
  const before = locateElement(doc.deck, "mine")!.element.frame;
  await mouse.move(x, y);
  await mouse.down();
  await mouse.move(x + 20, y, { steps: 4 });
  change();
  // The view hears of the change within this time. The check is that it keeps the change to itself, which has no state to wait on.
  await sleep(300);
  assert.notEqual(await shown("other"), `change ${count}`, "the view holds the change while the person drags");
  await mouse.move(x + 60, y, { steps: 4 });
  await mouse.up();
  await until(() => locateElement(doc.deck, "mine")!.element.frame.x > before.x, "the drag reaches the document");
  assert.equal(plain(doc.deck, "other"), `change ${count}`);
  await untilEqual(() => shown("other"), `change ${count}`, "the view shows the change after the drag");
  await vscode.commands.executeCommand("workbench.action.closeActiveEditor");
  console.log("VS Code: typing, notes and a drag keep what the person did while the document changes");
}
