import { createDocumentEditor, SlideCanvas } from "@ptica/canvas";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
} from "@ptica/core";
import { createSlideSdk } from "@ptica/sdk";

const sdk = createSlideSdk();
const deck = createEmptyDeck();
deck.slides.push(
  createSlide("s", [
    createTextBox("t", createFrame(100000, 100000, 3000000, 1000000), createTextBody([createParagraph([createTextRun("外部ツールバー")])])),
    createShape("rectangle", "rect", createFrame(700000, 1400000, 1500000, 1100000)),
  ]),
);
const editor = createDocumentEditor(deck, { document });
const canvas = new SlideCanvas(document.getElementById("canvas")!, { editor, width: 800 });
window.canvasExample = canvas;
document.getElementById("bold")!.onclick = () => canvas.text.format({ bold: true });
document.getElementById("undo")!.onclick = () => canvas.undo();
window.exportCanvasPptx = async () => {
  const { data, diagnostics } = await sdk.exportPptx(editor.deck, canvas.images.store);
  if (diagnostics.some((d) => d.severity === "error")) throw new Error(diagnostics.map((d) => d.message).join(" / "));
  return Array.from(data);
};
