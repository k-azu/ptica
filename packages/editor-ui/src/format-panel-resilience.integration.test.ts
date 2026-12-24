// @vitest-environment happy-dom
import { type CustomElement, createEmptyDeck, createFrame, createShape, createSlide } from "@ptica/core";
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
    customElement: { version: 1 },
    sections: () => [
      {
        id: "broken",
        title: "Broken",
        open: true,
        render() {
          throw new Error("render failed");
        },
      },
      {
        id: "working",
        title: "Working",
        render(host) {
          host.append("Works");
          return () => {
            disposeCalls++;
            throw new Error("disposer failed");
          };
        },
      },
    ],
    hiddenSections() {
      throw new Error("hiddenSections failed");
    },
    bubble() {
      throw new Error("bubble failed");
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
  // The section says why it is empty, and those around it work.
  const section = (id: string) => root!.querySelector(`.pg-properties [data-section="${id}"] .pg-section-body`)!;
  expect(section("broken").querySelector('[role="alert"]')!.textContent).toContain("ここの設定を出せませんでした");
  expect(section("working").textContent).toBe("Works");
  expect(section("arrange").querySelector('[aria-label="位置X(cm)"]')).not.toBeNull();
});

it("says in a section of its own that an extension cannot tell its sections", () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s1", [createShape("shape", "rect", createFrame(0, 0, 1000000, 1000000))]));
  root = document.createElement("div");
  document.body.append(root);
  const sdk = createEditorSdk({
    id: "test:broken",
    ui: [
      {
        id: "test:broken",
        label: "Broken",
        sections() {
          throw new Error("sections failed");
        },
      },
    ],
  });
  editor = new StandardEditor(root, { deck, sdk });
  editor.canvas.select(["shape"]);
  const sections = [...root.querySelectorAll<HTMLElement>(".pg-properties .pg-section")];
  expect(sections[0]!.textContent).toMatch(/^Brokenここの設定を出せませんでした/);
  expect(sections.map((node) => node.dataset.section)).toEqual(["test:broken", "fill", "line", "arrange", "description"]);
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
