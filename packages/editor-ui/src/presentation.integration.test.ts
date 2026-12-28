// @vitest-environment happy-dom
// A presentation as the person who gives it uses it: how it starts, moves and ends, and the slide it leads back to.
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
} from "@ptica/core";
import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { StandardEditor } from "./standard-editor.ts";

let ui: StandardEditor;
let root: HTMLElement;
const log = { write: vi.fn() };
beforeEach(() => {
  const deck = createEmptyDeck();
  deck.slides = ["one", "skipped", "three", "four"].map((id) => ({
    ...createSlide(id, [
      createShape(`${id}-shape`, "rect", createFrame(0, 0, 1000000, 1000000)),
      createTextBox(`${id}-text`, createFrame(0, 0, 4000000, 1000000), createTextBody([createParagraph([createTextRun(id)])])),
    ]),
    notes: `Notes of ${id}`,
    ...(id === "skipped" && { hidden: true }),
  }));
  const text = createTextBody([createParagraph([createTextRun("結論を書く")])]);
  const background = { kind: "none" } as const;
  const prompt = {
    ...createShape("prompt", "rect", createFrame(0, 0, 1000000, 1000000), { text }),
    placeholder: { kind: "title" as const },
  };
  deck.masters = [{ id: "master", name: "標準", background, theme: deck.theme, elements: [] }];
  deck.masterLayouts = [{ id: "layout", masterId: "master", name: "表題", background, elements: [prompt] }];
  const three = deck.slides[2]!;
  three.masterLayoutId = "layout";
  three.elements.push({
    ...createShape("title", "rect", createFrame(0, 0, 1000000, 1000000), { text: createTextBody([createParagraph([])]) }),
    placeholder: { kind: "title", sourceId: "prompt" },
  });
  root = document.body.appendChild(document.createElement("div"));
  ui = new StandardEditor(root, { deck, log });
});
afterEach(() => {
  ui.dispose();
  document.body.replaceChildren();
  vi.useRealTimers();
  vi.restoreAllMocks();
  log.write.mockClear();
});

const button = (label: string) =>
  [...document.querySelectorAll("button")].find((node) => (node.getAttribute("aria-label") ?? node.textContent) === label)!;
const show = () => document.querySelector<HTMLElement>(".pg-presentation");
const place = () => document.querySelector(".pg-presentation-place")!.textContent;
const drawn = (within: string) => show()!.querySelector<HTMLElement>(`${within} .cx-slide`)?.dataset.slideId;
const press = (key: string, target: EventTarget = document.activeElement!, init: KeyboardEventInit = {}) => {
  const event = new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true, ...init });
  target.dispatchEvent(event);
  return event.defaultPrevented;
};
const present = (how = "発表") => {
  button(how).click();
  return show()!;
};

it.each([
  ["このスライドから", { key: "F5", shiftKey: true }, "three"],
  ["最初から", { key: "F5" }, "one"],
  ["発表者の画面", { key: "F5", altKey: true }, "three"],
])("starts by a menu item and by its key: %s", (item, keys, first) => {
  ui.canvas.selectSlide(2);
  const starts = [() => present(item), () => press(keys.key, root.querySelector(".pg-canvas")!, keys)];
  for (const start of starts) {
    start();
    expect([drawn(".pg-presentation-slide"), show()!.classList.contains("pg-presenter")]).toEqual([first, item === "発表者の画面"]);
    // The key does nothing more while the presentation runs, and the application does not get it.
    expect(press(keys.key, show()!, keys)).toBe(true);
    press("Escape");
    expect(show()).toBeNull();
    ui.canvas.selectSlide(2);
  }
});

it("shows the end after the last slide, and goes back to editing at that slide with one more step", () => {
  present();
  press("ArrowRight");
  expect(place()).toBe("3 / 4");
  press(" ");
  press("PageDown");
  expect(show()!.querySelector(".pg-presentation-end")!.textContent).toBe("発表の終わりです");
  press("ArrowLeft");
  expect(drawn(".pg-presentation-slide")).toBe("four");
  press("ArrowRight");
  press("ArrowRight");
  expect([show(), ui.canvas.state.slideId]).toEqual([null, "four"]);
});

it("goes back to the slide that showed last on Escape, and gives the canvas the keys when what had them is gone", () => {
  ui.canvas.startEditing("one-text");
  press("F5", document.activeElement!, { shiftKey: true });
  expect(ui.canvas.state.mode.kind).toBe("select");
  press("End");
  press("Escape");
  expect(ui.canvas.state).toMatchObject({ slideId: "four", selection: [] });
  expect(document.activeElement).toBe(root.querySelector(".pg-canvas"));
  // On the same slide, what was selected stays.
  ui.canvas.select(["four-shape"]);
  present();
  press("Escape");
  expect(ui.canvas.state.selection).toEqual(["four-shape"]);
});

it("goes to the slide of a typed number, as the slide list and the pages count them", () => {
  present();
  press("4");
  expect(place()).toBe("スライド 4 へ");
  press("Enter");
  expect(place()).toBe("4 / 4");
  // Also to a slide that a presentation skips.
  press("2");
  press("Enter");
  expect(drawn(".pg-presentation-slide")).toBe("skipped");
  // Without such a slide it stays, and a move forgets the number.
  for (const key of ["9", "9", "Enter"]) press(key);
  expect(place()).toBe("2 / 4");
  for (const key of ["4", "Home", "Enter"]) press(key);
  expect(place()).toBe("3 / 4");
});

it("goes on with a press on the slide, and not with one on a control", () => {
  present();
  show()!.querySelector<HTMLElement>('[data-element-id="one-shape"]')!.click();
  expect(place()).toBe("3 / 4");
  show()!.click();
  expect(place()).toBe("4 / 4");
  button("前へ").click();
  show()!.querySelector<HTMLElement>(".pg-presentation-place")!.click();
  expect(place()).toBe("3 / 4");
});

it("leaves Space and Enter to a button that has the focus, and Enter after a number to the number", () => {
  present();
  button("前へ").focus();
  // The browser presses the button.
  expect([press(" "), press("Enter"), place()]).toEqual([false, false, "1 / 4"]);
  press("3");
  expect([press("Enter"), place()]).toEqual([true, "3 / 4"]);
});

it("hides the bar after three seconds without the pointer, and shows it again when it moves", () => {
  vi.useFakeTimers();
  present();
  const idle = () => show()!.hasAttribute("data-idle");
  vi.advanceTimersByTime(2900);
  show()!.dispatchEvent(new Event("pointermove", { bubbles: true }));
  vi.advanceTimersByTime(2900);
  expect(idle()).toBe(false);
  vi.advanceTimersByTime(200);
  expect(idle()).toBe(true);
  show()!.dispatchEvent(new Event("pointermove", { bubbles: true }));
  expect(idle()).toBe(false);
});

it("makes the screen black with B and brings it back, also at the end, and tells the presenter so", () => {
  const shade = () => show()!.querySelector<HTMLElement>(".pg-presentation-shade")!;
  present();
  press("b");
  expect([shade().hidden, shade().textContent]).toEqual([false, ""]);
  press("B", document.activeElement!, { shiftKey: true });
  expect(shade().hidden).toBe(true);
  press("Escape");
  present("発表者の画面");
  press("b");
  expect([shade().hidden, shade().textContent]).toEqual([false, "黒くしています"]);
  expect(button("画面を黒く").getAttribute("aria-pressed")).toBe("true");
  press("End");
  press("ArrowRight");
  button("画面を黒く").click();
  expect([shade().hidden, show()!.querySelector(".pg-presentation-end")]).toEqual([true, expect.anything()]);
});

it("shows the presenter the slide, the next one and the notes, which the keys scroll", () => {
  const presenter = present("発表者の画面");
  const notes = presenter.querySelector<HTMLElement>(".pg-presenter-notes")!;
  const scrolled = vi.spyOn(notes, "scrollBy");
  expect([drawn(".pg-presentation-slide"), drawn(".pg-presenter-next"), notes.textContent]).toEqual(["one", "three", "Notes of one"]);
  press("ArrowDown", presenter, { ctrlKey: true });
  expect([scrolled.mock.calls.length, place()]).toEqual([1, "1 / 4"]);
  // With the focus in the notes the browser scrolls them, and the other keys still move.
  notes.focus();
  expect([press("ArrowDown"), place()]).toEqual([false, "1 / 4"]);
  press("ArrowRight");
  expect([place(), notes.textContent]).toEqual(["3 / 4", "Notes of three"]);
  // A new drawing of the same slide leaves the notes where the presenter reads them.
  notes.scrollTop = 40;
  press("b");
  expect(notes.scrollTop).toBe(40);
  press("ArrowRight");
  expect([drawn(".pg-presenter-next"), presenter.querySelector(".pg-presenter-next")!.textContent]).toEqual([
    undefined,
    "発表の終わりです",
  ]);
  press("ArrowRight");
  expect([presenter.querySelector(".pg-presenter-next")!.textContent, notes.textContent]).toEqual(["", ""]);
});

it("tells the presenter of the hidden slides that come next, and opens them with H and with a press", () => {
  ui.canvas.execute([{ type: "setSlideProps", slideId: "four", props: { hidden: true } }], "Hide");
  const presenter = present("発表者の画面");
  const hidden = presenter.querySelector<HTMLButtonElement>(".pg-presenter-hidden")!;
  expect([hidden.hidden, hidden.textContent]).toEqual([false, "間に非表示のスライド 2（H で開く）"]);
  press("h");
  expect([place(), hidden.hidden]).toEqual(["2 / 4", true]);
  // Tab goes past the button while there is nothing to open.
  for (let step = 0; step < 20; step++) {
    press("Tab");
    expect(document.activeElement).not.toBe(hidden);
  }
  press("ArrowRight");
  expect([place(), hidden.textContent]).toEqual(["3 / 4", "このあとに非表示のスライド 4（H で開く）"]);
  // Questions come at the end, where the slides for them still open.
  press("ArrowRight");
  expect([place(), hidden.hidden]).toEqual(["終わり", false]);
  hidden.focus();
  hidden.click();
  expect([place(), hidden.hidden, document.activeElement]).toEqual(["4 / 4", true, presenter]);
  press("H", presenter, { shiftKey: true });
  expect(place()).toBe("4 / 4");
});

it("says why the screen does not fill and what else to do, and takes the words away at the end", async () => {
  present();
  await vi.waitFor(() =>
    expect(ui.notice?.text).toBe("全画面にできませんでした。大きく見せるときは、ブラウザーを F11 で全画面にしてください。"),
  );
  expect(show()!.contains(root.ownerDocument.querySelector(".pg-notice"))).toBe(true);
  expect(log.write).toHaveBeenCalledWith("全画面にできませんでした", expect.objectContaining({ code: "fullscreen-refused" }));
  press("Escape");
  expect(ui.notice).toBeUndefined();
});

it("says why the window for the audience does not open and what else to do", () => {
  vi.spyOn(window, "open").mockReturnValue(null);
  present("発表者の画面");
  button("聞く人の画面を開く").click();
  expect(ui.notice).toEqual({
    kind: "error",
    text: "聞く人の画面を開けませんでした。このページのポップアップを許可してから、もう一度開いてください。",
  });
});

it("ends when the person leaves the full screen, but only closes the list of keys while it is open", () => {
  let full: Element | null = null;
  Object.defineProperty(document, "fullscreenElement", { configurable: true, get: () => full });
  const change = (element: Element | null) => {
    full = element;
    document.dispatchEvent(new Event("fullscreenchange"));
  };
  change(present());
  ui.toggleKeyList();
  change(null);
  expect([show()?.isConnected, document.querySelector(".pg-key-list[open]")]).toEqual([true, null]);
  change(show());
  change(null);
  expect(show()).toBeNull();
  Reflect.deleteProperty(document, "fullscreenElement");
});

it("shows a layout that was open again after it, with its selection, and leads from there to the slide that showed last", () => {
  const { canvas } = ui;
  const list = () => root.querySelector<HTMLElement>(".pg-designs")!.hidden;
  canvas.selectSlide(2);
  expect(root.querySelector(".pg-canvas")!.textContent).toContain("結論を書く");
  canvas.openDesign("layout");
  canvas.select(["prompt"]);
  let toggles = 0;
  canvas.subscribe(() => (toggles += Number(canvas.state.design === null)));
  // It starts at the slide from before, and shows no prompt of a layout.
  present();
  expect([drawn(".pg-presentation-slide"), show()!.textContent]).toEqual(["three", expect.not.stringContaining("結論を書く")]);
  press("ArrowRight");
  press("Escape");
  expect(canvas.state).toMatchObject({ slideId: "layout", design: { backTo: "four" }, selection: ["prompt"] });
  expect([list(), toggles]).toEqual([false, 0]);
  button("編集に戻る").click();
  expect([canvas.state.slideId, list()]).toEqual(["four", true]);
  // The key starts at the first slide from there too, and the end on the slide from before changes nothing.
  canvas.openDesign("layout");
  press("F5", root.querySelector(".pg-canvas")!);
  expect(drawn(".pg-presentation-slide")).toBe("one");
  press("End");
  press("Escape");
  expect(canvas.state).toMatchObject({ slideId: "layout", design: { backTo: "four" } });
});
