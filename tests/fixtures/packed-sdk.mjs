import assert from "node:assert/strict";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  setPlainText,
} from "@ptica/core";
import { loadDocument, saveDocument } from "@ptica/document";
import { barChartExtension } from "@ptica/extension-bar-chart";
import { chartExtension } from "@ptica/extension-chart";
import { insertText as insertOfficeText } from "@ptica/extension-office/model";
import { smartArtExtension } from "@ptica/extension-smartart";
import { vegaLiteExtension } from "@ptica/extension-vega-lite";
import { DocumentSession, hostToolDefinitions } from "@ptica/host-tools";
import { createDeckTools } from "@ptica/llm-tools";
import { exportPptx, importPptx } from "@ptica/ooxml";
import { createSlideSdk } from "@ptica/sdk";
import { createRenderSdk } from "@ptica/sdk/render";

// The Office model re-exports the application API of the core through another subpath of the packed core.
assert.equal(typeof insertOfficeText, "function");
for (const value of [
  saveDocument,
  loadDocument,
  exportPptx,
  importPptx,
  createDeckTools,
  DocumentSession,
  hostToolDefinitions,
  chartExtension,
  barChartExtension,
  smartArtExtension,
  vegaLiteExtension,
  createRenderSdk,
])
  assert.ok(value);

const sdk = createSlideSdk();
function textBox(id, y, text) {
  return createTextBox(id, createFrame(0, y, 2000000, 500000), createTextBody([createParagraph([createTextRun(text)])]));
}
function slideText(deck) {
  return deck.slides[0].elements.map((element) => {
    assert.equal(element.type, "shape");
    return element.text.paragraphs[0].inlines.map((run) => run.text).join("");
  });
}

const deck = createEmptyDeck();
deck.slides.push(createSlide("s1", [textBox("title", 0, "Draft"), textBox("body", 600000, "First draft")]));
const editor = sdk.createEditor(deck);
const proposal = editor.propose({ baseVersion: editor.version, operations: setPlainText(editor.deck, { elementId: "title" }, "Reviewed") });
assert.equal(editor.transact({ operations: setPlainText(editor.deck, { elementId: "body" }, "Human edit") }).ok, true);
assert.equal(editor.accept(proposal).ok, true);
assert.equal(editor.undo().ok, true);
assert.deepEqual(slideText(editor.deck), ["Draft", "Human edit"]);
assert.equal(editor.redo().ok, true);

const { data, diagnostics } = await sdk.exportPptx(editor.deck);
assert.deepEqual(diagnostics, []);
const imported = sdk.importPptx(data);
assert.equal(imported.deck.slides.length, 1);
assert.deepEqual(slideText(imported.deck), ["Reviewed", "Human edit"]);

// Verify packed .ptica save/load and MCP host tools against the packed SDK.
const saved = sdk.saveDocument(editor.deck, {});
const loaded = sdk.loadDocument(saved);
assert.equal(loaded.deck.slides.length, 1);
assert.deepEqual(loadDocument(saveDocument(editor.deck, {})).deck, loaded.deck);
const session = new DocumentSession(sdk, loaded.deck, async () => true);
assert.ok(hostToolDefinitions(createDeckTools(session.editor)).tools.length > 0);

// History retains both snapshots across later edits.
const written = await session.run(
  "edit_deck",
  {
    baseVersion: session.editor.version,
    title: "Title",
    edits: [{ type: "setPlainText", elementId: "title", text: "Agent edit" }],
  },
  {},
);
assert.equal(written.ok, true, written.error?.message);
assert.deepEqual(slideText(session.editor.deck), ["Agent edit", "Human edit"]);
await session.apply(setPlainText(session.editor.deck, { elementId: "body" }, "Later edit"), session.editor.version);
const history = session.changes.compare(session.changes.list()[0].id);
assert.deepEqual(slideText(history.before), ["Reviewed", "Human edit"]);
assert.deepEqual(slideText(history.deck), ["Agent edit", "Human edit"]);
assert.deepEqual(slideText(session.editor.deck), ["Agent edit", "Later edit"]);
