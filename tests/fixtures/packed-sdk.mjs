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
import { createSlideSdk } from "@ptica/sdk";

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
const proposal = editor.propose({ baseVersion: editor.version, operations: setPlainText(editor.deck, "title", "Reviewed") });
assert.equal(editor.transact({ operations: setPlainText(editor.deck, "body", "Human edit") }).ok, true);
assert.equal(editor.accept(proposal).ok, true);
assert.equal(editor.undo().ok, true);
assert.deepEqual(slideText(editor.deck), ["Draft", "Human edit"]);
assert.equal(editor.redo().ok, true);

const { data, diagnostics } = await sdk.exportPptx(editor.deck);
assert.deepEqual(diagnostics, []);
const imported = sdk.importPptx(data);
assert.equal(imported.deck.slides.length, 1);
assert.deepEqual(slideText(imported.deck), ["Reviewed", "Human edit"]);
