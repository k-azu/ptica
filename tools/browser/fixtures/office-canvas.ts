import { SlideCanvas } from "@ptica/canvas";
import { createEmptyDeck, createFrame, createShape, createSlide } from "@ptica/core";
import { officeExtension } from "@ptica/extension-office";
import { officeCanvasOptions } from "@ptica/extension-office/canvas";
import { createSlideSdk } from "@ptica/sdk";

const sdk = createSlideSdk(officeExtension),
  deck = createEmptyDeck();
deck.slides.push(createSlide("s", [createShape("star", "rect", createFrame(1200000, 900000, 3200000, 2900000))]));
const editor = sdk.createEditor(deck);
const change = editor.transact({
  operations: editor.command("office.setGeometry", { elementId: "star", shape: { geometry: "star5", adjustments: { adj: 19098 } } }),
});
if (!change.ok) throw new Error(change.errors.map((error) => error.message).join(" / "));
const canvas = new SlideCanvas(document.getElementById("canvas")!, { editor, ...officeCanvasOptions, width: 800 });
canvas.select(["star"]);
window.canvasExample = canvas;
window.exportCanvasPptx = async () => Array.from((await sdk.exportPptx(editor.deck)).data);
