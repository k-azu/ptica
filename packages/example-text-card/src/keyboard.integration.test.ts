// @vitest-environment happy-dom
import { SlideCanvas } from "@ptica/canvas";
import { Editor } from "@ptica/extension-office/app-api";
import { createEmptyDeck, createFrame, createSlide } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { createTextCard, createTextCardExtensions } from "./index.ts";
import { textCardEditorExtension } from "./ui.ts";

it("edits the texts of the card one after the other with the keys", () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createTextCard("card", createFrame(100000, 100000, 4000000, 2200000))]));
  const root = document.body.appendChild(document.createElement("div"));
  const { renderers, canvas: options } = textCardEditorExtension;
  const canvas = new SlideCanvas(root, {
    editor: new Editor(deck, { extensions: createTextCardExtensions() }),
    customRenderers: renderers,
    plugins: options.plugins,
  });
  root.querySelector<HTMLElement>(".pg-canvas")!.focus();
  const press = (key: string, shiftKey = false) => {
    document.activeElement!.dispatchEvent(new KeyboardEvent("keydown", { key, shiftKey, bubbles: true, cancelable: true }));
    const { mode, selection } = canvas.state;
    return mode.kind === "text" ? mode.textSlot : selection.join();
  };
  expect(press("Tab")).toBe("card");
  expect(press("Enter")).toBe("title");
  expect(press("Tab")).toBe("body");
  expect(press("Tab", true)).toBe("title");
  expect(press("Tab", true)).toBe("card");
  expect(press("Enter")).toBe("title");
  press("Tab");
  expect(press("Tab")).toBe("card");
  expect(canvas.state.mode.kind).toBe("select");
  canvas.dispose();
  root.remove();
});
