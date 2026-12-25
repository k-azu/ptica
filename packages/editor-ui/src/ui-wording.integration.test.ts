// @vitest-environment happy-dom
// A person reads why the editor UI did not take a value in its Japanese, below the field. A host that calls a public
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
const problemOf = (root: HTMLElement, label: string) =>
  document.getElementById(field(root, label).getAttribute("aria-describedby") ?? "")?.textContent;
const field = (root: HTMLElement, label: string) => root.querySelector<HTMLInputElement>(`.pg-inspector input[aria-label="${label}"]`)!;
/** Types a value into a field and commits it, as Enter does. */
function commit(input: HTMLInputElement, value: string): void {
  input.value = value;
  input.dispatchEvent(new Event("input", { bubbles: true }));
  input.dispatchEvent(new Event("change", { bubbles: true }));
}

it("says below a field of the format panel why its value cannot be taken, until the person corrects it", async () => {
  const { ui, root } = mount();
  ui.canvas.select(["rect"]);
  const before = ui.canvas.editor.deck;
  const problem = (label: string) => problemOf(root, label);
  commit(field(root, "位置X(cm)"), "");
  expect(problem("位置X(cm)")).toBe("数値を入力してください");
  commit(field(root, "回転(度)"), "999");
  expect(problem("回転(度)")).toBe("-360〜360° の範囲で入力してください");
  commit(field(root, "横幅(cm)"), "0");
  expect(problem("横幅(cm)")).toBe("0.01 cm 以上の値を入力してください");
  expect(ui.canvas.editor.deck).toBe(before);
  expect(ui.notice).toBeUndefined();

  // Another field of the section applies its value, and the wrong ones stay as the person typed them.
  commit(field(root, "位置Y(cm)"), "5");
  await frame();
  const { frame: moved } = ui.canvas.editor.deck.slides[0]!.elements[0]!;
  expect(moved).toEqual({ ...before.slides[0]!.elements[0]!.frame, y: 1800000 });
  expect([field(root, "位置X(cm)").value, field(root, "回転(度)").value]).toEqual(["", "999"]);
  expect(problem("回転(度)")).toBe("-360〜360° の範囲で入力してください");

  commit(field(root, "回転(度)"), "90");
  await frame();
  expect(ui.canvas.editor.deck.slides[0]!.elements[0]!.frame.rot).toBe(90 * 60000);
  expect([problem("回転(度)"), problem("位置X(cm)")]).toEqual([undefined, "数値を入力してください"]);
});

it("says below a field of an extension why it was not applied, without running its onChange", () => {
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
        customElement: { version: 1 },
        sections: () => [
          {
            id: "card",
            title: "Card",
            open: true,
            render(host) {
              const fields = new PropertyFields(host);
              fields.input("title", "Title", "a").required = true;
              fields.number("count", "Count", 1);
              fields.onChange(changed);
            },
          },
        ],
      },
    ],
  });
  const { ui, root } = mount(sdk);
  ui.canvas.select(["card"]);
  commit(field(root, "Title"), "");
  const problem = (label: string) => problemOf(root, label);
  expect(problem("Title")).toBe("値を入力してください");
  commit(field(root, "Title"), "b");
  expect(problem("Title")).toBeUndefined();
  commit(field(root, "Count"), "");
  expect(problem("Count")).toBe("数値を入力してください");
  expect(changed).toHaveBeenCalledTimes(1);
});

it("throws an English error with a code when a host reads a field that holds no number", () => {
  const fields = new PropertyFields(document.body);
  fields.number("size", "大きさ", undefined);
  expect(() => fields.stored("size")).toThrow(new OperationError("invalid-number", "The field size holds no number."));
});

it("tells of a master that was edited into more than one slide", () => {
  const editor = new Editor(createEmptyDeck());
  editor.transact({ operations: [{ type: "insertSlide", index: 0, slide: createSlide("s") }] });
  editor.transact({ operations: addStandardMaster(editor.deck, "m") });
  const sdk = createEditorSdk();
  const root = document.createElement("div");
  document.body.append(root);
  let child!: StandardEditor;
  const failures: string[] = [];
  openMasterLibrary(root, {
    sdk,
    current: () => ({ deck: editor.deck, images: {}, slideId: "s", version: editor.version }),
    apply: () => true,
    failed: (_what, error) => failures.push((error as OperationError).code),
    edit: (host, data) => {
      child = new StandardEditor(host, { ...data, sdk, designMode: true });
      editors.push(child);
      return child;
    },
  });
  child.canvas.editor.transact({ operations: [{ type: "insertSlide", index: 1, slide: createSlide("extra") }] });
  const dialog = root.querySelector<HTMLDialogElement>('dialog[aria-label="マスター編集"]')!;
  [...dialog.querySelectorAll("button")].find((button) => button.textContent === "標準マスターを追加")!.click();
  expect(failures).toEqual(["invalid-slide-count"]);
});
