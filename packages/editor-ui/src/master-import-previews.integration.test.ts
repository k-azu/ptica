// @vitest-environment happy-dom
// The window that imports masters from another file draws a preview of each master. A preview that leaves the window
// releases its view, with the custom elements drawn in it, while the editor stays open.
import { type CustomElement, createDeck, createEmptyDeck, createFrame, createSlide } from "@ptica/core";
import { ExtensionRegistry, JsonValue } from "@ptica/core/app-api";
import { CustomRendererRegistry } from "@ptica/renderer";
import { afterEach, expect, it, vi } from "vitest";
import { createEditorSdk } from "./editor-sdk.ts";
import { StandardEditor } from "./standard-editor.ts";

// The standard editor draws master and layout previews in happy-dom, where style updates take most of the time.
vi.setConfig({ testTimeout: 20_000 });

const ID = "test:counted";
/** The custom elements that are drawn and not yet disposed. */
const live = new Set<object>();
const sdk = createEditorSdk({
  id: ID,
  model: new ExtensionRegistry({ elements: [{ id: ID, version: 1, schema: JsonValue }] }),
  renderers: new CustomRendererRegistry([
    {
      id: ID,
      version: 1,
      create(_element, context) {
        const view = { element: context.document.createElement("div"), update() {}, dispose: () => live.delete(view) };
        live.add(view);
        return view;
      },
    },
  ]),
});

let ui: StandardEditor | undefined;
afterEach(() => {
  for (const dialog of document.querySelectorAll("dialog")) dialog.close();
  ui?.dispose();
  document.body.replaceChildren();
  live.clear();
});

it("releases the previews of a source when another source replaces it and when the window closes", async () => {
  const source = createDeck();
  source.masters![0]!.name = "Counted";
  const element: CustomElement = {
    type: "custom",
    id: "counted",
    name: "Counted",
    role: "none",
    description: "",
    frame: createFrame(0, 0, 1000000, 1000000),
    extension: ID,
    dataVersion: 1,
    data: {},
    references: { assets: {}, elements: {} },
  };
  source.masters![0]!.elements.push(element);
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  const root = document.createElement("div");
  document.body.append(root);
  const files = { owner: "application" as const, loadDocumentSource: async () => ({ deck: source, images: {} }) };
  ui = new StandardEditor(root, { deck, sdk, files });
  const button = (text: string) => [...root.querySelectorAll("button")].find((b) => b.textContent === text)!;
  const choose = async () => {
    button("Pticaファイルを選ぶ").click();
    await vi.waitFor(() => expect(root.querySelector('[aria-label="取り込む: Counted"]')).not.toBeNull());
  };

  root.querySelector<HTMLButtonElement>('.pg-scope-bar button[data-scope="document"]')!.click();
  button("別のファイルから取り込む").click();
  expect(live.size).toBe(0);
  await choose();
  expect(live.size).toBe(1);
  await choose();
  expect(live.size).toBe(1);
  root.querySelector<HTMLDialogElement>(".pg-master-import")!.close();
  expect(root.querySelector(".pg-master-import")).toBeNull();
  expect(live.size).toBe(0);
});
