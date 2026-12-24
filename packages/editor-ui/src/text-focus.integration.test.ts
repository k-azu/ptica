// @vitest-environment happy-dom
// While text is edited, a person sets values beside it. After the keyboard the focus stays on the control, and after the
// pointer it is in the text. tests/browser/text/panel-focus-check.ts goes through the controls in a browser.
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
} from "@ptica/extension-office/model";
import { afterEach, beforeEach, expect, it } from "vitest";
import { nextFrame as frame, press as key, openPopover } from "../../../tests/fixtures/panel.ts";
import { StandardEditor } from "./standard-editor.ts";

let ui: StandardEditor;
let root: HTMLElement;
beforeEach(() => {
  const deck = createEmptyDeck();
  const text = createTextBody([createParagraph([createTextRun("本文")])]);
  deck.slides.push(createSlide("s", [createTextBox("a", createFrame(0, 0, 3000000, 1000000), text)]));
  root = document.body.appendChild(document.createElement("div"));
  ui = new StandardEditor(root, { deck });
  // The panel draws itself for text that is edited only a moment later, and has its fields from the element until then.
  ui.canvas.select(["a"]);
  ui.canvas.startEditing("a");
  ui.canvas.text.setSelection(0, 1);
});
afterEach(() => {
  ui.dispose();
  document.body.replaceChildren();
});

const edited = () => root.querySelector('.pg-canvas [contenteditable="true"]');
const panel = <T extends HTMLElement>(label: string) => root.querySelector<T>(`.pg-properties [aria-label="${label}"]`)!;
const header = (label: string) => root.querySelector<HTMLButtonElement>(`.pg-header [aria-label="${label}"]`)!;
const FOCUSABLE = "button, input, select, textarea, summary, [tabindex]";

/** What a press with the pointer does in a browser, which also moves the focus unless the page prevents that. */
function press(node: HTMLElement): void {
  const init = { bubbles: true, cancelable: true, button: 0 };
  node.dispatchEvent(new PointerEvent("pointerdown", init));
  if (node.dispatchEvent(new MouseEvent("mousedown", init))) {
    const next = node.closest<HTMLElement>(FOCUSABLE);
    if (next) next.focus();
    else (document.activeElement as HTMLElement).blur();
  }
  node.dispatchEvent(new PointerEvent("pointerup", init));
  node.click();
}

it("gives the focus to the text after a press on a button or beside the controls, also from a field", () => {
  const targets = {
    toggle: () => panel("太字").closest<HTMLElement>(".pg-toggle")!,
    choice: () => panel("中央揃え"),
    section: () => root.querySelector<HTMLElement>(".pg-properties .pg-section-head")!,
    blank: () => root.querySelector<HTMLElement>(".pg-scope-bar")!,
    bubble: () => root.querySelector<HTMLElement>('.pg-bubble [aria-label="太字"]')!,
    undo: () => header("元に戻す"),
  };
  for (const [name, target] of Object.entries(targets)) {
    panel("文字の大きさ(pt)").focus();
    press(target());
    expect(document.activeElement, name).toBe(edited());
  }
  press(panel("文字の大きさ(pt)"));
  expect(document.activeElement).toBe(panel("文字の大きさ(pt)"));
});

it("leaves the words that the person selected beside the slide", () => {
  const words = root.querySelector<HTMLElement>(".pg-scope-bar")!;
  panel("文字の大きさ(pt)").focus();
  const init = { bubbles: true, button: 0 };
  words.dispatchEvent(new PointerEvent("pointerdown", init));
  getSelection()!.selectAllChildren(words);
  words.dispatchEvent(new PointerEvent("pointerup", init));
  words.click();
  expect(document.activeElement).not.toBe(edited());
});

it("leaves the focus on a button that a key runs, until the button cannot be used", async () => {
  const run = (button: HTMLElement) => {
    button.focus();
    key(button, "Enter");
    button.click();
  };
  run(panel("太字"));
  await frame();
  expect(document.activeElement).toBe(panel("太字"));
  run(panel("中央揃え"));
  await frame();
  expect(document.activeElement).toBe(panel("中央揃え"));
  run(header("元に戻す"));
  expect(document.activeElement).toBe(header("元に戻す"));
  run(header("元に戻す"));
  expect(header("元に戻す").disabled).toBe(true);
  expect(document.activeElement).toBe(edited());
});

it("goes back to the text with Escape, after a field took back what was typed there", () => {
  const size = panel<HTMLInputElement>("文字の大きさ(pt)");
  size.focus();
  size.value = "99";
  size.dispatchEvent(new Event("input", { bubbles: true }));
  key(size, "Escape");
  expect([size.value, document.activeElement]).toEqual(["18", size]);
  key(size, "Escape");
  expect(document.activeElement).toBe(edited());
  expect(ui.canvas.state.mode).toMatchObject({ kind: "text", selection: { anchor: 0, focus: 1 } });
});

it("leaves the focus in a popover, and gives it back by how the person used the popover", () => {
  const font = panel("フォント");
  const list = () => root.querySelector<HTMLElement>(".pg-list-popover")!;
  press(font);
  expect(list().contains(document.activeElement)).toBe(true);
  // A modifier is held for what comes next, and Escape only closes the list.
  key(document.activeElement!, "Shift");
  key(document.activeElement!, "Escape");
  expect(document.activeElement).toBe(edited());

  font.focus();
  key(font, "Enter");
  expect(list().contains(document.activeElement)).toBe(true);
  key(document.activeElement!, "Escape");
  expect(document.activeElement).toBe(font);
});

it("leaves the focus in a menu while it is open", () => {
  const summary = root.querySelector<HTMLElement>('.pg-footer summary[aria-label="表示"]')!;
  const menu = summary.closest("details")!;
  press(summary);
  expect([menu.open, document.activeElement]).toEqual([true, summary]);
  const item = [...menu.querySelectorAll("button")].find((button) => button.textContent === "グリッド線")!;
  press(item);
  expect([menu.open, document.activeElement]).toEqual([true, item]);
  key(item, "Escape");
  expect([menu.open, document.activeElement]).toEqual([false, edited()]);

  summary.focus();
  key(summary, "Enter");
  summary.click();
  key(summary, "Escape");
  expect([menu.open, document.activeElement]).toEqual([false, summary]);
});

it("keeps the control that is pressed while the value of the field before it applies", async () => {
  ui.canvas.exitMode("text");
  await frame();
  const size = panel<HTMLInputElement>("文字の大きさ(pt)");
  const centered = panel("中央揃え");
  const init = { bubbles: true, button: 0 };
  size.focus();
  size.value = "33";
  size.dispatchEvent(new Event("input", { bubbles: true }));
  centered.dispatchEvent(new PointerEvent("pointerdown", init));
  size.dispatchEvent(new Event("change", { bubbles: true }));
  size.blur();
  await frame();
  expect(centered.isConnected).toBe(true);
  centered.dispatchEvent(new PointerEvent("pointerup", init));
  centered.click();
  const element = ui.canvas.editor.deck.slides[0]!.elements[0]!;
  expect(element).toMatchObject({ text: { paragraphs: [{ align: "center", inlines: [{ style: { size: 3300 } }] }] } });
  await frame();
  await frame();
  expect(centered.isConnected).toBe(false);
});

it("keeps the focus in a popover on a press beside its controls", () => {
  const colors = openPopover(panel("文字の色"));
  const focused = document.activeElement;
  expect(colors.contains(focused)).toBe(true);
  press(colors.querySelector("h3")!);
  expect(document.activeElement).toBe(focused);
});
