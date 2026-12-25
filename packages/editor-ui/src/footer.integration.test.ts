// @vitest-environment happy-dom
// The right end of the footer: the view menu, the zoom and the key list. The zoom's keys are those of the one-slide view of a comparison.
import { addTable, createEmptyDeck, createFrame, createShape, createSlide } from "@ptica/extension-office/model";
import { afterEach, expect, it, vi } from "vitest";
import { StandardEditor } from "./standard-editor.ts";
import { ZoomControl } from "./zoom-control.ts";

let ui: StandardEditor | undefined;
let root: HTMLElement;
function setup(container: HTMLElement = document.body): void {
  const deck = createEmptyDeck();
  deck.slides = [createSlide("s1", [createShape("box", "rect", createFrame(0, 0, 1000000, 1000000))])];
  root = container.appendChild(document.createElement("div"));
  ui = new StandardEditor(root, { deck, fitToViewport: true });
}
afterEach(() => {
  ui?.dispose();
  ui = undefined;
  document.body.replaceChildren();
});

const end = () => root.querySelector<HTMLElement>(".pg-footer .pg-footer-end")!;
const select = () => end().querySelector<HTMLSelectElement>('select[aria-label="表示倍率"]')!;
const zoomButton = (label: string) => end().querySelector<HTMLButtonElement>(`button[aria-label="${label}"]`)!;
const view = () => {
  const { zoom, fit } = ui!.canvas.state.view;
  return fit ?? zoom;
};
const press = (key: string, target: Element, init: KeyboardEventInit = {}) => {
  const event = new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true, ...init });
  target.dispatchEvent(event);
  return event.defaultPrevented;
};

it("holds the view menu, the zoom and the key list at the right end of the footer, and leaves the insert tools alone in the dock", () => {
  setup();
  expect(
    [...end().querySelectorAll("summary, button, select")]
      .filter((node) => !node.closest(".pg-menu-panel"))
      .map((node) => node.getAttribute("aria-label")),
  ).toEqual(["表示", "縮小", "表示倍率", "拡大", "キーの一覧"]);
  expect(end().querySelector(".pg-menu-panel")!.textContent).toContain("ルーラー");
  expect([...root.querySelector(".pg-dock")!.children].map((node) => node.className)).toEqual(["pg-toolbar"]);
  expect(select().value).toBe("fit");
  select().value = "0.5";
  select().dispatchEvent(new Event("change"));
  expect(view()).toBe(0.5);
  zoomButton("拡大").click();
  expect([view(), select().value]).toEqual([0.75, "0.75"]);
  zoomButton("縮小").click();
  zoomButton("縮小").click();
  expect([view(), zoomButton("縮小").disabled]).toEqual([0.25, true]);
  // A zoom from elsewhere, such as a pinch, shows as it is.
  ui!.canvas.view.setZoom(1.23);
  expect(select().selectedOptions[0]!.textContent).toBe("123%");
});

it("goes back to the zoom on screen, also one between the levels, when a choice could not change it", () => {
  const control = new ZoomControl(document, () => {});
  const choice = control.element.querySelector("select")!;
  for (const zoom of [1, 1.23]) {
    control.show(zoom, null);
    choice.value = "0.5";
    choice.dispatchEvent(new Event("change"));
    expect(choice.value).toBe(String(zoom));
  }
});

it("zooms with the keys on the canvas, in the slide list and on a button, but never where the person types", () => {
  setup();
  const canvas = root.querySelector(".pg-canvas")!;
  expect([press("1", canvas), view()]).toEqual([true, 1]);
  expect([press("+", root.querySelector(".pg-thumb")!), view()]).toEqual([true, 1.5]);
  expect([press("-", zoomButton("縮小")), view()]).toEqual([true, 1]);
  expect([press("0", canvas), view()]).toEqual([true, "fit"]);
  expect([press("1", canvas, { altKey: true }), press("1", select()), view()]).toEqual([false, false, "fit"]);
});

it("zooms only with Ctrl and a key while something is selected or its text is edited", () => {
  setup();
  const canvas = root.querySelector(".pg-canvas")!;
  const zoomToSelection = vi.spyOn(ui!.canvas.view, "zoomToSelection");
  const { deck } = ui!.canvas.editor;
  ui!.canvas.execute(addTable(deck, deck.slides[0]!.id, "table", createFrame(0, 0, 3000000, 1000000)));
  for (const zoom of ["table", "text"]) {
    if (zoom === "table") ui!.canvas.select(["table"]);
    else {
      ui!.canvas.insert({ kind: "text" });
      expect(ui!.canvas.state.mode.kind).toBe("text");
    }
    const target = root.querySelector('.pg-canvas [contenteditable="true"]') ?? canvas;
    for (const key of ["1", "+", "-", "0", "2"]) expect([press(key, target), view()]).toEqual([false, "fit"]);
    const seen = [
      ["1", 1],
      ["+", 1.5],
      ["=", 2],
      ["-", 1.5],
      ["0", "fit"],
    ] as const;
    for (const [key, shown] of seen) expect([press(key, target, { ctrlKey: true }), view()]).toEqual([true, shown]);
    zoomToSelection.mockClear();
    expect(press("2", target, { ctrlKey: true })).toBe(true);
    expect(zoomToSelection).toHaveBeenCalledOnce();
  }
  expect(ui!.canvas.state.mode.kind).toBe("text");
  // A field of the panel keeps its keys.
  const field = document.createElement("input");
  root.append(field);
  expect(press("1", field, { ctrlKey: true })).toBe(false);
});

it("still zooms with the keys when the editor is mounted inside an outer dialog", () => {
  const outer = document.body.appendChild(document.createElement("dialog"));
  setup(outer);
  const canvas = root.querySelector(".pg-canvas")!;
  expect([press("1", canvas), view()]).toEqual([true, 1]);
  expect([press("+", canvas), view()]).toEqual([true, 1.5]);
});
