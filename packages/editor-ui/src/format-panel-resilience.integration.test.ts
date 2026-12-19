// @vitest-environment happy-dom
import { type CustomElement, createEmptyDeck, createFrame, createSlide } from "@ptica/core";
import { ExtensionRegistry, JsonValue } from "@ptica/core/app-api";
import { CustomRendererRegistry } from "@ptica/renderer";
import { afterEach, expect, it, vi } from "vitest";
import { createEditorSdk } from "./editor-sdk.ts";
import type { EditorUiExtension } from "./extensions.ts";
import { StandardEditor } from "./standard-editor.ts";

let root: HTMLDivElement | undefined;
let editor: StandardEditor | undefined;

afterEach(() => {
  editor?.dispose();
  editor = undefined;
  root?.remove();
  root = undefined;
  vi.restoreAllMocks();
});

it("isolates throwing EditorUiExtension hooks and disposers without breaking subsequent selection updates", () => {
  const consoleSpy = vi.spyOn(console, "error").mockImplementation(() => {});
  const custom: CustomElement = {
    type: "custom",
    id: "custom-1",
    name: "Card",
    role: "none",
    description: "",
    frame: createFrame(0, 0, 1000000, 1000000),
    extension: "test:broken",
    dataVersion: 1,
    data: { value: 1 },
    references: { assets: {}, elements: {} },
  };
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s1", [custom]));

  let disposeCalls = 0;
  const brokenUi: EditorUiExtension = {
    id: "test:broken",
    label: "Broken",
    elementLabel() {
      throw new Error("elementLabel failed");
    },
    elementScope() {
      throw new Error("elementScope failed");
    },
    customElement: {
      version: 1,
      properties() {
        return () => {
          disposeCalls++;
          throw new Error("disposer failed");
        };
      },
    },
  };

  root = document.createElement("div");
  document.body.append(root);
  const sdk = createEditorSdk({
    id: "test:broken",
    model: new ExtensionRegistry({ elements: [{ id: "test:broken", version: 1, schema: JsonValue }] }),
    renderers: new CustomRendererRegistry([
      { id: "test:broken", version: 1, create: () => ({ element: document.createElement("div"), update() {}, dispose() {} }) },
    ]),
    ui: [brokenUi],
  });
  editor = new StandardEditor(root, { deck, sdk });

  expect(() => editor!.canvas.select(["custom-1"])).not.toThrow();
  expect(() => editor!.canvas.select([])).not.toThrow();
  expect(() => editor!.canvas.select(["custom-1"])).not.toThrow();
  expect(disposeCalls).toBe(1);
  expect(consoleSpy).toHaveBeenCalled();
});

it("closes open modal dialogs attached to the editor root when disposed", () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s1"));
  root = document.createElement("div");
  document.body.append(root);
  editor = new StandardEditor(root, { deck });

  const dialog = document.createElement("dialog");
  const closed = vi.fn();
  dialog.addEventListener("close", closed);
  root.append(dialog);
  dialog.open = true;

  editor.dispose();
  editor = undefined;

  expect(dialog.isConnected).toBe(false);
  expect(closed).toHaveBeenCalledTimes(1);
});
