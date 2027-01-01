// @vitest-environment happy-dom
// The key list shows every key that the editor takes, and no key that does nothing.
import { canvasKeys, findKeys, type KeyPress, textKeys } from "@ptica/canvas";
import {
  createDeck,
  createEmptyDeck,
  createFrame,
  createImage,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  groupElements,
} from "@ptica/extension-office/model";
import { officeEditorExtension } from "@ptica/extension-office/ui";
import { afterEach, expect, it, vi } from "vitest";
import { type EditedByAi, editedByAi } from "../../../tests/fixtures/edited-by-ai.ts";
import { compareSlideKeys } from "./changes/compare-slide.ts";
import { compareKeys } from "./changes/compare-view.ts";
import { createEditorSdk } from "./editor-sdk.ts";
import {
  COMPARISON_KEYS,
  DESIGN_LIST_KEYS,
  EDITING_KEYS,
  editorKeys,
  type KeyListGroup,
  type KeyListRow,
  PRESENT_KEYS,
  PRESENTATION_KEYS,
  SLIDE_LIST_KEYS,
} from "./key-list.ts";
import { presentationKeys } from "./presentation.ts";
import { slideListKeys } from "./slide-menu.ts";
import { StandardEditor, type StandardEditorOptions } from "./standard-editor.ts";
import { zoomKeys } from "./zoom-control.ts";

let root: HTMLElement;
let ui: StandardEditor | undefined;
let app: EditedByAi | undefined;
afterEach(() => {
  ui?.dispose();
  app?.ui.dispose();
  ui = app = undefined;
  vi.restoreAllMocks();
  document.body.replaceChildren();
});

function sample() {
  const deck = createEmptyDeck();
  const frame = createFrame(1000000, 1000000, 2000000, 1000000);
  deck.assets.push({ id: "picture", kind: "image", uri: "asset:picture", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
  const listed = createParagraph([createTextRun("項目")], { bullet: { kind: "char", char: "•", size: 100000 }, level: 1 });
  deck.slides = ["s1", "s2", "s3"].map((id) =>
    createSlide(id, [
      createShape(`${id}-shape`, "rect", frame),
      createTextBox(`${id}-text`, frame, createTextBody([listed])),
      createTable(`${id}-table`, frame, 1, 3),
      createShape(`${id}-round`, "roundRect", frame),
      createImage(`${id}-image`, "picture", frame),
    ]),
  );
  deck.sections = [{ id: "section", name: "はじめに", slideIds: ["s1", "s2", "s3"] }];
  return deck;
}
function open(options: Partial<StandardEditorOptions> = {}): void {
  root = document.body.appendChild(document.createElement("div"));
  ui = new StandardEditor(root, { deck: sample(), sdk: createEditorSdk(officeEditorExtension), ...options });
  ui.canvas.selectSlide(1);
}
function press(target: Element, { key, mod, shift, alt }: KeyPress): boolean {
  const keys = { ctrlKey: !!mod, shiftKey: shift === true, altKey: !!alt };
  const event = new KeyboardEvent("keydown", { key, ...keys, bubbles: true, cancelable: true });
  target.dispatchEvent(event);
  return event.defaultPrevented;
}
const button = (label: string) =>
  [...root.querySelectorAll<HTMLButtonElement>("button")].find((node) => (node.getAttribute("aria-label") ?? node.textContent) === label)!;
const dialog = () => document.querySelector<HTMLDialogElement>(".pg-key-list");
const lines = () =>
  [...dialog()!.querySelectorAll("section")].map((group) => ({
    title: group.querySelector("h3")!.textContent!,
    rows: [...group.querySelectorAll("dl > div")].map((line) => ({
      keys: [...line.querySelectorAll("kbd")].map((node) => node.textContent!),
      text: line.querySelector("dd")!.textContent!,
    })),
  }));

const surface = () => root.querySelector(".pg-canvas")!;
const editText = () => {
  ui!.canvas.startEditing("s2-text");
  const text = root.querySelector('.pg-canvas [contenteditable="true"]')!;
  getSelection()!.selectAllChildren(text);
  return text;
};
/** Where the keys of a row work, by what the row says, or else by the title of its group. */
const PLACES: Record<string, () => Element> = {
  文書: surface,
  検索の窓: () => {
    press(surface(), { key: "f", mod: true });
    return root.querySelector(".pg-find input")!;
  },
  選んだもの: () => {
    // In the middle of the slide, where Tab finds an element on both sides.
    ui!.canvas.select(["s2-text"]);
    ui!.canvas.copyFormat("sticky");
    return surface();
  },
  文字のあるもの: () => {
    ui!.canvas.select(["s2-text"]);
    return surface();
  },
  "2つ以上": () => {
    ui!.canvas.select(["s2-shape", "s2-text"]);
    return surface();
  },
  "グループ、表": () => {
    ui!.canvas.select(["s2-table"]);
    return surface();
  },
  "画像、グラフ": () => {
    ui!.canvas.select(["s2-image"]);
    return surface();
  },
  グループ: () => {
    ui!.canvas.editStructure(() => groupElements(ui!.canvas.editor.deck, ["s2-shape", "s2-text"], "group"), { label: "グループ化" });
    return surface();
  },
  形を変えられる図形: () => {
    ui!.canvas.select(["s2-round"]);
    return surface();
  },
  折れ線のハンドル: () => {
    ui!.canvas.insertElement(createShape("elbow", "bentConnector3", createFrame(1000000, 1000000, 2000000, 2000000)));
    ui!.canvas.select(["elbow"]);
    press(surface(), { key: "F2", shift: true });
    return document.activeElement!;
  },
  表のセル: () => {
    const table = ui!.canvas.editor.deck.slides[1]!.elements[2]!;
    if (table.type !== "table") throw new Error("Not a table");
    ui!.canvas.selectCells({ tableId: table.id, anchor: table.cells[1]!.id, focus: table.cells[1]!.id });
    return surface();
  },
  切り抜き: () => {
    ui!.canvas.startCropping("s2-image");
    return surface();
  },
  "文字のあるもの、編集中": editText,
  編集中: editText,
  見え方: surface,
  文字のあるものを選んでいないとき: surface,
  スライド一覧: () => root.querySelector('.pg-thumb[data-slide-id="s2"]')!,
  ほかの文書のスライドを貼り付けた後: () => {
    const { clipboard } = ui!.canvas;
    const deck = sample();
    const other = {
      ...deck,
      slides: [createSlide("other", [createShape("box", "rect", createFrame(0, 0, 900000, 900000))])],
      sections: [],
    };
    other.theme = { ...deck.theme, colors: { ...deck.theme.colors, accent1: "112233" } };
    ui!.replaceDocument(other, {});
    clipboard.copySlides();
    ui!.replaceDocument(deck, {});
    clipboard.pasteSlides(clipboard.slideClipboard!);
    return root.querySelector(".pg-thumb")!;
  },
  セクションの見出し: () => root.querySelector(".pg-section-title")!,
  自由曲線を描くとき: () => {
    root.querySelector<HTMLButtonElement>('[aria-label="図形を挿入"]')!.click();
    button("自由曲線を描く").click();
    return surface();
  },
  何も選んでいないとき: surface,
  置く所を選ぶとき: () => {
    ui!.canvas.place({ kind: "text" });
    return surface();
  },
  発表: () => {
    button("発表").click();
    return document.querySelector(".pg-presentation")!;
  },
  発表者の画面: () => {
    button("発表者の画面").click();
    return document.querySelector(".pg-presentation")!;
  },
};
/** The browser runs these, as clipboard events or as its own paste. */
const BROWSER = new Set([...canvasKeys.presses("copy", "cut", "paste"), ...textKeys.presses("pastePlain")]);

const START = { ...PRESENT_KEYS, title: "文書" };
const ROWS = [...EDITING_KEYS, SLIDE_LIST_KEYS, START, PRESENTATION_KEYS].flatMap(({ title, rows }) =>
  rows.map(({ action, keys, when }) => ({ title, action, place: when ?? title, keys: keys.filter((key) => !BROWSER.has(key)) })),
);
it.each(ROWS.filter(({ keys }) => keys.length))("takes every key that the list shows: $title, $action", ({ place, keys }) => {
  for (const key of keys) {
    open();
    expect([key.key, press(PLACES[place]!(), key)]).toEqual([key.key, true]);
    ui!.dispose();
    document.body.replaceChildren();
  }
});

// Each key acts on a layout that was just opened, which draws the list and the panel again: about 0.8 s alone and three
// times that beside other test files.
it(
  "shows the keys of the list of masters and layouts while it takes the place of the slide list, and takes them",
  {
    timeout: 20_000,
  },
  () => {
    const { masters, masterLayouts } = createDeck();
    const deck = { ...sample(), masters: masters!, masterLayouts: masterLayouts! };
    open({ deck });
    const edit = () => ui!.canvas.openDesign(masterLayouts![1]!.id);
    edit();
    ui!.toggleKeyList();
    const titles = lines().map(({ title }) => title);
    expect(titles).toContain(DESIGN_LIST_KEYS.title);
    expect(titles).not.toContain(SLIDE_LIST_KEYS.title);
    ui!.toggleKeyList();
    for (const { keys, when } of DESIGN_LIST_KEYS.rows)
      for (const key of keys) {
        // Closes the menu or the field that the key before opened, and takes back its change.
        ui!.canvas.closeDesign();
        ui!.canvas.undo();
        edit();
        const target = when ? surface() : root.querySelector('.pg-designs [aria-current="true"]')!;
        expect([key.key, press(target, key)]).toEqual([key.key, true]);
      }
    expect(ui!.canvas.state.design).toBeNull();
  },
);

it("takes the keys that an extension adds for its tool", () => {
  open();
  ui!.toggleKeyList();
  const group = lines().find(({ title }) => title === "自由曲線を描くとき")!;
  expect(group.rows.map(({ keys }) => keys.join(" "))).toEqual(["Enter", "C", "↑ ↓ ← →", "Space", "Backspace Ctrl+Z", "Esc"]);
  ui!.toggleKeyList();
  const target = PLACES[group.title]!();
  for (const key of ["ArrowUp", " ", "Backspace", "Escape"]) expect([key, press(target, { key })]).toEqual([key, true]);
  expect(ui!.canvas.state.mode.kind).toBe("select");
});

it("shows every key of the tables that the handlers match", () => {
  const shown = new Set(
    [...EDITING_KEYS, SLIDE_LIST_KEYS, PRESENT_KEYS, PRESENTATION_KEYS, ...COMPARISON_KEYS].flatMap(({ rows }) =>
      rows.flatMap(({ keys }) => keys),
    ),
  );
  for (const table of [
    canvasKeys,
    textKeys,
    findKeys,
    editorKeys,
    zoomKeys,
    slideListKeys,
    presentationKeys,
    compareKeys,
    compareSlideKeys,
  ])
    expect(table.presses().filter((key) => !shown.has(key))).toEqual([]);
});

it("shows only the keys of a comparison while it takes the place of the canvas", async () => {
  root = document.body.appendChild(document.createElement("div"));
  app = editedByAi(root, sample());
  const id = await app.write([{ type: "setPlainText", elementId: "s2-text", text: "書き直した" }]);
  root.querySelector<HTMLButtonElement>(`.pg-change-card[data-change="${id}"] button`)!.click();
  await app.settle();
  const pane = root.querySelector(".pg-compare-pane")!;
  expect(press(pane, { key: "/", mod: true })).toBe(true);
  expect(lines().map(({ title }) => title)).toEqual([...COMPARISON_KEYS, PRESENT_KEYS].map(({ title }) => title));
  press(dialog()!, { key: "/", mod: true });
  expect(dialog()).toBeNull();
  const taken = (rows: readonly KeyListRow[]) =>
    rows.flatMap(({ action, keys }) => keys.filter((key) => key.key !== "Escape" && !press(pane, key)).map(() => action));
  const rows = COMPARISON_KEYS[0]!.rows.filter(({ keys }) => !editorKeys.presses().includes(keys[0]!));
  expect(taken(rows)).toEqual([]);
  root.querySelector<HTMLButtonElement>('.pg-compare-card button[title="押すと大きく表示"]')!.click();
  await app.settle();
  expect(taken(COMPARISON_KEYS[1]!.rows)).toEqual([]);
  expect([press(pane, { key: "Escape" }), root.querySelectorAll(".pg-compare-one").length]).toEqual([true, 0]);
  expect([press(pane, { key: "Escape" }), root.hasAttribute("data-comparing")]).toEqual([true, false]);
});

it("opens from the footer and with Ctrl+/ also from a field, keeps the keys to itself, and closes with the same key", () => {
  open();
  const help = root.querySelector<HTMLButtonElement>(".pg-footer-end > :last-child")!;
  expect([help.getAttribute("aria-label"), help.title]).toEqual(["キーの一覧", "キーの一覧　Ctrl+/"]);
  help.click();
  expect(lines()[0]!.rows[0]).toEqual({ keys: ["Ctrl+Z", "Ctrl+Shift+Z"], text: "元に戻す、やり直す" });
  ui!.canvas.select(["s2-shape"]);
  press(dialog()!.querySelector("h2")!, { key: "Delete" });
  expect(ui!.canvas.editor.deck.slides[1]!.elements).toHaveLength(5);
  expect(press(dialog()!, { key: "/", mod: true })).toBe(true);
  expect(dialog()).toBeNull();
  for (const target of [PLACES.検索の窓!(), editText(), root.querySelector(".pg-inspector input, .pg-inspector select")!]) {
    expect(press(target, { key: "/", mod: true })).toBe(true);
    expect(dialog()).not.toBeNull();
    ui!.toggleKeyList();
  }
});

it("shows only the keys of a presentation while one runs", () => {
  open();
  button("発表").click();
  const show = document.querySelector(".pg-presentation")!;
  expect(press(show, { key: "/", mod: true })).toBe(true);
  expect(lines()).toEqual([{ title: "発表", rows: expect.any(Array) }]);
  expect(lines()[0]!.rows.map(({ text }) => text)).toEqual(
    PRESENTATION_KEYS.rows.map(({ action, when }) => action + (when ? `（${when}）` : "")),
  );
  // The list lies over the slides and keeps the keys to itself.
  expect(show.contains(dialog())).toBe(true);
  press(dialog()!, { key: "Escape" });
  expect(show.isConnected).toBe(true);
  press(dialog()!, { key: "/", mod: true });
  expect(dialog()).toBeNull();
  // It ends with the presentation, and the next press opens the list of the editor.
  ui!.toggleKeyList();
  press(show, { key: "Escape" });
  expect(dialog()).toBeNull();
  ui!.toggleKeyList();
  expect(lines()[0]!.title).toBe("文書");
});

it("names the keys as a Mac does", () => {
  vi.spyOn(navigator, "platform", "get").mockReturnValue("MacIntel");
  open();
  ui!.toggleKeyList();
  expect(lines()[0]!.rows[0]!.keys).toEqual(["⌘Z", "⇧⌘Z"]);
  expect(lines().find(({ title }) => title === "見え方")!.rows[0]).toEqual({
    keys: ["+", "−"],
    text: "拡大、縮小。選んでいるときは ⌘ を足す（何も選んでいないとき）",
  });
});

it("leaves the key to an application that opens the list itself, and shows the application's own keys", () => {
  const save: KeyListGroup = { title: "文書", rows: [{ keys: [{ key: "s", mod: true }], action: "保存" }] };
  open({ keys: { opensKeyList: true, groups: [save] } });
  expect(press(surface(), { key: "/", mod: true })).toBe(false);
  expect(dialog()).toBeNull();
  ui!.toggleKeyList();
  expect(lines()[0]!.rows.at(-1)).toEqual({ keys: ["Ctrl+S"], text: "保存" });
  expect(lines().filter(({ title }) => title === "文書")).toHaveLength(1);
});
