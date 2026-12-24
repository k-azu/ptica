// @vitest-environment happy-dom
// A person reads why the editor UI did not do something in its Japanese, on the status line. A host that calls a public
// method reads the code and the English message of the error it throws.
import { type CustomElement, createEmptyDeck, createFrame, createShape, createSlide } from "@ptica/core";
import { addStandardMaster, Editor, ExtensionRegistry, JsonValue, OperationError } from "@ptica/core/app-api";
import { CustomRendererRegistry } from "@ptica/renderer";
import { afterEach, expect, it, vi } from "vitest";
import { createEditorSdk, type EditorSdk } from "./editor-sdk.ts";
import { openMasterLibrary } from "./master-library.ts";
import { PropertyFields } from "./property-fields.ts";
import { StandardEditor } from "./standard-editor.ts";

const editors: StandardEditor[] = [];
afterEach(() => {
  for (const dialog of document.querySelectorAll("dialog")) dialog.close();
  for (const editor of editors.splice(0)) editor.dispose();
  document.body.replaceChildren();
});

const card: CustomElement = {
  type: "custom",
  id: "card",
  name: "Card",
  role: "none",
  description: "",
  frame: createFrame(0, 0, 1000000, 1000000),
  extension: "test:card",
  dataVersion: 1,
  data: {},
  references: { assets: {}, elements: {} },
};

function mount(sdk?: EditorSdk) {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createShape("rect", "rect", createFrame(1000000, 1000000, 1000000, 1000000)), card]));
  const root = document.createElement("div");
  document.body.append(root);
  const ui = new StandardEditor(root, { deck, ...(sdk ? { sdk } : {}) });
  editors.push(ui);
  return { ui, root };
}
const frame = () => new Promise<void>((resolve) => requestAnimationFrame(() => resolve()));
const field = (root: HTMLElement, label: string) => root.querySelector<HTMLInputElement>(`.pg-inspector input[aria-label="${label}"]`)!;
/** Types a value into a field and commits it, as Enter does. */
function commit(input: HTMLInputElement, value: string): void {
  input.value = value;
  input.dispatchEvent(new Event("input", { bubbles: true }));
  input.dispatchEvent(new Event("change", { bubbles: true }));
}
const status = (ui: StandardEditor) => [ui.canvas.view.layout.status.textContent, ui.canvas.view.layout.status.hasAttribute("data-error")];

it("tells a person why the format panel did not apply an empty or out-of-range number, and shows the value again", async () => {
  const { ui, root } = mount();
  ui.canvas.select(["rect"]);
  const before = ui.canvas.editor.deck;
  const x = field(root, "位置X(cm)").value;
  commit(field(root, "位置X(cm)"), "");
  expect(status(ui)).toEqual(["数値を入力してください", true]);
  commit(field(root, "回転(度)"), "999");
  expect(status(ui)).toEqual(["-360〜360 の範囲で入力してください", true]);
  commit(field(root, "横幅(cm)"), "0");
  expect(status(ui)).toEqual(["0.00001 以上の値を入力してください", true]);
  expect(ui.canvas.editor.deck).toBe(before);
  await frame();
  expect([field(root, "位置X(cm)").value, field(root, "回転(度)").value]).toEqual([x, "0"]);
});

it("tells a person why an extension's fields were not applied, without running its onChange", () => {
  const changed = vi.fn();
  const sdk = createEditorSdk({
    id: "test:card",
    model: new ExtensionRegistry({ elements: [{ id: "test:card", version: 1, schema: JsonValue }] }),
    renderers: new CustomRendererRegistry([
      { id: "test:card", version: 1, create: () => ({ element: document.createElement("div"), update() {}, dispose() {} }) },
    ]),
    ui: [
      {
        id: "test:card",
        label: "Card",
        customElement: {
          version: 1,
          properties(host) {
            const fields = new PropertyFields(host, "Card");
            fields.input("title", "Title", "a").required = true;
            fields.input("count", "Count", 1, "number");
            fields.onChange(changed);
          },
        },
      },
    ],
  });
  const { ui, root } = mount(sdk);
  ui.canvas.select(["card"]);
  commit(field(root, "Title"), "");
  expect(status(ui)).toEqual(["値を入力してください", true]);
  commit(field(root, "Title"), "b");
  commit(field(root, "Count"), "");
  expect(status(ui)).toEqual(["数値を入力してください", true]);
  expect(changed).toHaveBeenCalledTimes(1);
});

it("throws an English error with a code when a host reads a field that holds no number", () => {
  const fields = new PropertyFields(document.body);
  fields.input("size", "大きさ", "", "number");
  expect(() => fields.number("size")).toThrow(new OperationError("invalid-number", "The field size holds no number."));
});

it("shows the dialog's text for a master edited into more than one slide, from the code of the error", () => {
  const editor = new Editor(createEmptyDeck());
  editor.transact({ operations: [{ type: "insertSlide", index: 0, slide: createSlide("s") }] });
  editor.transact({ operations: addStandardMaster(editor.deck, "m") });
  const sdk = createEditorSdk();
  const root = document.createElement("div");
  document.body.append(root);
  let child!: StandardEditor;
  openMasterLibrary(root, {
    sdk,
    current: () => ({ deck: editor.deck, images: {}, slideId: "s", version: editor.version }),
    apply: () => true,
    edit: (host, data) => {
      child = new StandardEditor(host, { ...data, sdk, designMode: true });
      editors.push(child);
      return child;
    },
  });
  child.canvas.editor.transact({ operations: [{ type: "insertSlide", index: 1, slide: createSlide("extra") }] });
  const dialog = root.querySelector<HTMLDialogElement>('dialog[aria-label="マスター編集"]')!;
  [...dialog.querySelectorAll("button")].find((button) => button.textContent === "標準マスターを追加")!.click();
  expect(dialog.querySelector(':scope > [role="status"]')!.textContent).toBe("マスターとレイアウトは、スライド1枚で編集してください。");
});
