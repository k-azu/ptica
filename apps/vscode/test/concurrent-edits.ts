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
import { ToolError } from "@ptica/host-tools";
import type { Browser, Frame } from "playwright";
import * as vscode from "vscode";
import { officeSdk } from "../../../tests/fixtures/office-sdk.ts";
import { bridgeRequest } from "../src/bridge.ts";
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

  await checkAgentWrites(root, frame, doc);
  await vscode.commands.executeCommand("workbench.action.closeActiveEditor");
  console.log("VS Code: typing, notes and a drag keep what the person did while the document changes");
}

/**
 * An agent writes through MCP while the person types in another shape. The write is one step of VS Code's undo history,
 * and the change can be taken back later, after the person edited more.
 */
async function checkAgentWrites(root: vscode.Uri, frame: Frame, doc: ScenarioDocument): Promise<void> {
  const call = (name: string, args: Record<string, unknown> = {}) =>
    bridgeRequest(root.fsPath, "/call", { name, arguments: { document: doc.uri.toString(), ...args } }) as Promise<{
      version: number;
      changeId: string;
      status?: string;
      changes?: { id: string; applied?: { slides: string[] }; takenBack?: { slides: string[] } }[];
    }>;
  const write = (elementId: string, value: string, baseVersion: number) =>
    call("edit_deck", { baseVersion, title: "Rewrite", edits: [{ type: "setPlainText", elementId, text: value }] });
  const { keyboard } = frame.page();
  const other = plain(doc.deck, "other");
  const read = await call("read_deck");
  await frame.locator('.pg-canvas [data-element-id="mine"]').first().dblclick();
  await frame.locator('[contenteditable="true"]').waitFor();
  await keyboard.press("Control+a");
  await keyboard.type("Before. ", { delay: 15 });
  await untilEqual(() => plain(doc.deck, "mine"), "Before. ", "the text replaces what was selected");
  let typing = true;
  const typed = (async () => {
    let count = 0;
    while (typing) {
      await keyboard.type("x", { delay: 15 });
      count++;
    }
    return `Before. ${"x".repeat(count)}`;
  })();
  const written = await write("other", "By the agent", read.version);
  assert.equal(plain(doc.deck, "other"), "By the agent", "the write is in the document once the call returns");
  assert.ok(await frame.locator('[contenteditable="true"]').count(), "the person can go on typing");
  typing = false;
  const mine = await typed;
  await untilEqual(() => plain(doc.deck, "mine"), mine, "what the person types meanwhile reaches the document");
  // The person changed this text after the read, so their text stays and the agent learns of it.
  await assert.rejects(
    () => write("mine", "By the agent", read.version),
    (error: unknown) => error instanceof ToolError && error.body.code === "edit-conflict",
  );
  assert.equal(plain(doc.deck, "mine"), mine);

  // A write waits until the person ends a composition.
  await frame.locator('[contenteditable="true"]').evaluate((node) => {
    node.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true }));
  });
  let landed = false;
  const waiting = write("other", "After the composition", written.version).then((result) => {
    landed = true;
    return result;
  });
  // The check is that the write does not land, which has no state to wait on.
  await sleep(400);
  assert.deepEqual([landed, plain(doc.deck, "other")], [false, "By the agent"]);
  await frame.locator('[contenteditable="true"]').evaluate((node) => {
    node.dispatchEvent(new CompositionEvent("compositionend", { bubbles: true, data: "" }));
  });
  const second = await waiting;
  assert.equal(plain(doc.deck, "other"), "After the composition");
  await vscode.commands.executeCommand("undo");
  assert.deepEqual([plain(doc.deck, "other"), plain(doc.deck, "mine")], ["By the agent", mine], "one undo removes the write alone");

  await keyboard.type("!");
  await untilEqual(() => plain(doc.deck, "mine"), `${mine}!`, "a later edit of the person reaches the document");
  await keyboard.press("Escape");
  assert.equal((await call("revert_change", { changeId: written.changeId })).status, "taken-back");
  assert.deepEqual([plain(doc.deck, "other"), plain(doc.deck, "mine")], [other, `${mine}!`], "the change goes and the later edit stays");
  assert.equal((await call("revert_change", { changeId: second.changeId })).status, "already-taken-back");
  await vscode.commands.executeCommand("undo");
  assert.equal(plain(doc.deck, "other"), "By the agent", "taking a change back is one step of the history");
  // The person looks at the change in the view and takes it back there, which the document hears of like of any edit.
  await frame.getByRole("tab", { name: "AI", exact: true }).click();
  const cards = frame.locator(".pg-change-card");
  await untilEqual(
    () => cards.evaluateAll((nodes) => nodes.map((node) => node.hasAttribute("data-taken-back"))),
    [true, false],
    "the AI tab lists both changes, the last one first, with what is left of them",
  );
  await cards.nth(1).getByRole("button", { name: "確認する", exact: true }).click();
  const figures = frame.locator(".pg-compare-card figure");
  await untilEqual(
    () =>
      figures.evaluateAll((nodes) =>
        nodes.map((node) => node.querySelector('[data-element-id="other"]')?.textContent?.replaceAll("\u200b", "")),
      ),
    [other, "By the agent"],
    "the comparison draws the document without the change beside the document",
  );
  const takeBack = frame.getByRole("button", { name: "このスライドを元に戻す", exact: true });
  const mark = frame.locator(".pg-compare-card").getByText("元に戻した", { exact: true });
  await takeBack.click();
  await untilEqual(() => plain(doc.deck, "other"), other, "the button of the slide takes the change back");
  await mark.waitFor();
  // The comparison follows VS Code's undo and redo while it is open.
  await vscode.commands.executeCommand("undo");
  await takeBack.waitFor();
  await vscode.commands.executeCommand("redo");
  await mark.waitFor();
  await keyboard.press("Escape");
  await frame.locator(".pg-compare-pane").waitFor({ state: "hidden" });
  await frame.waitForFunction(
    (value) => document.querySelector('.pg-canvas [data-element-id="other"]')?.textContent?.replaceAll("\u200b", "") === value,
    other,
  );
  assert.deepEqual(
    (await call("read_deck")).changes?.map(({ takenBack }) => takenBack),
    [{ slides: ["slide-1"] }, { slides: ["slide-1"] }],
  );
}
