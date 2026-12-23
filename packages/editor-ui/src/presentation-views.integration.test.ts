// @vitest-environment happy-dom
// The presenter view draws each slide with the custom renderers of the editor. A view that no window shows any more is
// disposed while the presentation goes on.
import { type CustomElement, createEmptyDeck, createFrame, createParagraph, createSlide, createTextBody, createTextBox } from "@ptica/core";
import { ExtensionRegistry, JsonValue } from "@ptica/core/app-api";
import { CustomRendererRegistry } from "@ptica/renderer";
import { afterEach, expect, it, vi } from "vitest";
import { createEditorSdk } from "./editor-sdk.ts";
import { StandardEditor } from "./standard-editor.ts";

const ID = "test:counted";
/** The slides of the custom elements that are drawn and not yet disposed. */
const live = new Map<object, string>();
const sdk = createEditorSdk({
  id: ID,
  model: new ExtensionRegistry({ elements: [{ id: ID, version: 1, schema: JsonValue }] }),
  renderers: new CustomRendererRegistry([
    {
      id: ID,
      version: 1,
      create(element, context) {
        const view = { element: context.document.createElement("div"), update() {}, dispose: () => live.delete(view) };
        live.set(view, element.id.replace("card-", ""));
        return view;
      },
    },
  ]),
});
const card = (slideId: string): CustomElement => ({
  type: "custom",
  id: `card-${slideId}`,
  name: "Card",
  role: "none",
  description: "",
  frame: createFrame(0, 0, 1000000, 1000000),
  extension: ID,
  dataVersion: 1,
  data: {},
  references: { assets: {}, elements: {} },
});

let ui: StandardEditor | undefined;
afterEach(() => {
  ui?.dispose();
  document.body.replaceChildren();
  live.clear();
  vi.restoreAllMocks();
});

it("disposes the view of the audience window after the person closes the window", () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("a", [card("a")]), createSlide("b", [card("b")]), createSlide("c", [card("c")]));
  const root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, { deck, sdk });
  // A window with its own document, which close() marks closed as a browser does.
  const audience = {
    closed: false,
    document: document.implementation.createHTMLDocument("audience"),
    addEventListener() {},
    focus() {},
    close() {
      this.closed = true;
    },
  };
  vi.spyOn(window, "open").mockReturnValue(audience as unknown as Window);
  const button = (text: string) => [...document.querySelectorAll("button")].find((b) => b.textContent === text)!;
  const shown = () => [...live.values()].sort();
  const editing = shown();

  button("発表者ビュー").click();
  expect(shown()).toEqual([...editing, "a", "b"].sort());
  button("聴衆用ウィンドウ").click();
  expect(shown()).toEqual([...editing, "a", "a", "b"].sort());
  audience.close();
  button("次のスライド").click();
  expect(shown()).toEqual([...editing, "b", "c"].sort());
  button("発表を終了").click();
  expect(shown()).toEqual(editing);
});

it("shows the prompt of an empty placeholder while editing, and not in a presentation", () => {
  const empty = (id: string) =>
    createTextBox(id, createFrame(0, 0, 4000000, 2000000), createTextBody([createParagraph([])]), { placeholder: { kind: "title" } });
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("a", [empty("title-a")]), createSlide("b", [empty("title-b")]));
  const root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, { deck, sdk });
  expect(root.querySelector(".pg-canvas .cx-placeholder-prompt")).not.toBeNull();
  const button = (text: string) => [...document.querySelectorAll("button")].find((b) => b.textContent === text)!;
  const starts = [root.querySelector<HTMLButtonElement>('[aria-label="発表を開始"]')!, button("発表者ビュー")];
  for (const start of starts) {
    start.click();
    const shown = document.querySelector(".pg-presentation")!;
    expect(shown.querySelector('[data-element-id="title-a"]')).not.toBeNull();
    expect(shown.querySelector(".cx-placeholder-prompt")).toBeNull();
    button("発表を終了").click();
  }
});
