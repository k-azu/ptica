// @vitest-environment happy-dom
// A person edits masters and layouts in the place of the slides: the one document changes at once, with its one history.
import {
  addSlide,
  applyMasterLayout,
  createDeck,
  createEmptyDeck,
  createFrame,
  createImage,
  createMasterLayout,
  createShape,
  createSlide,
  type Deck,
  deleteMasterLayout,
  Editor,
  masterPlaceholder,
  type Operation,
  setPlainText,
  slideTheme,
  upsertSlideMaster,
} from "@ptica/extension-office/model";
import { afterEach, describe, expect, it, vi } from "vitest";
import { StandardEditor, type StandardEditorOptions } from "./standard-editor.ts";

// Every test builds the standard editor with the pictures of masters and layouts in happy-dom, where style updates take
// most of the time. Tests take up to three seconds in a full run, so give them room under concurrent load.
vi.setConfig({ testTimeout: 20_000 });

let ui: StandardEditor;
let root: HTMLElement;
afterEach(() => {
  for (const d of document.querySelectorAll("dialog")) d.close();
  ui?.dispose();
  document.body.replaceChildren();
});

function start(deck: Deck, files?: StandardEditorOptions["files"]) {
  root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, { deck, ...(files ? { files } : {}) });
  return root;
}
/** One slide with the layout of one master, which has a graphic. */
function setup(files?: StandardEditorOptions["files"]) {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  const e = new Editor(deck);
  e.transact({
    operations: upsertSlideMaster(e.deck, {
      id: "m",
      name: "標準",
      background: deck.slides[0]!.background,
      elements: [createShape("logo", "rect", createFrame(0, 0, 100000, 100000)), masterPlaceholder("title", "title")],
    }),
  });
  e.transact({ operations: createMasterLayout(e.deck, "m", "l", "タイトル") });
  e.transact({ operations: applyMasterLayout(e.deck, "s", "l") });
  return start(e.deck, files);
}
/** A slide with the layout タイトルと本文 of the standard master, with its text written. */
function setupStandard(files?: StandardEditorOptions["files"]) {
  const e = new Editor(createDeck());
  e.transact({ operations: addSlide(e.deck, "first") });
  return start(e.deck, files);
}

const deck = () => ui.canvas.editor.deck;
const button = (parent: ParentNode, text: string) =>
  [...parent.querySelectorAll("button")].find((b) => b.textContent === text || b.getAttribute("aria-label") === text)!;
const choose = (label: string) => root.querySelector<HTMLButtonElement>(`[aria-label="${label}"]`)!.click();
const thumb = (label: string) => root.querySelector<HTMLButtonElement>(`.pg-designs [aria-label="${label}"]`)!;
const scope = (name: string) =>
  [...root.querySelectorAll<HTMLButtonElement>(".pg-scope-bar button")].find(({ textContent }) => textContent === name)!.click();
/** Opens the layout of the slide that shows. */
const edit = () => button(root, "レイアウトを編集").click();
const leave = () => button(root, "編集に戻る").click();
const press = (target: Element, key: string, init: KeyboardEventInit = {}) =>
  target.dispatchEvent(new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true, ...init }));
const menu = (label: string) => {
  thumb(label).dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true }));
  return root.querySelector<HTMLElement>('[role="menu"]')!;
};
const item = (label: string) =>
  [...root.querySelectorAll<HTMLButtonElement>('[role="menuitem"]')].find((node) => node.textContent!.startsWith(label))!;
const effect = () => root.querySelector(".pg-design-effect")!.textContent;
function change(label: string, value: string) {
  const field = root.querySelector<HTMLInputElement>(`[aria-label="${label}"]`)!;
  field.value = value;
  field.dispatchEvent(new Event("change", { bubbles: true }));
}
const others = (run: (deck: Deck) => Operation[]) =>
  expect(ui.canvas.editor.transact({ operations: run(deck()), origin: "external" }).ok).toBe(true);

describe("the masters of another file", () => {
  const files = (load: () => Promise<{ deck: Deck; images: Record<string, Uint8Array> } | undefined>) => ({
    owner: "application" as const,
    loadDocumentSource: load,
  });
  const named = () => {
    const source = createDeck();
    source.masters![0]!.name = "外部デザイン";
    return source;
  };
  const dialog = () => root.querySelector<HTMLDialogElement>("dialog.pg-master-import")!;
  const browse = () => button(dialog(), "Pticaファイルを選ぶ").click();
  const openImport = () => {
    edit();
    button(root, "マスターを追加").click();
    item("別のファイルから取り込む").click();
  };
  const take = async () => {
    openImport();
    expect(button(dialog(), "選んだマスターを取り込む").disabled).toBe(true);
    browse();
    await vi.waitFor(() => expect(dialog().querySelector('[aria-label="取り込む: 外部デザイン"]')).not.toBeNull());
    choose("取り込む: 外部デザイン");
    button(dialog(), "選んだマスターを取り込む").click();
    await vi.waitFor(() => expect(dialog()).toBeNull());
  };

  it("come into the document in one step, and the first of them shows", async () => {
    setup(files(async () => ({ deck: named(), images: {} })));
    const before = deck();
    await take();
    const after = deck();
    expect(after.masters).toHaveLength(2);
    expect(after.masterLayouts).toHaveLength(7);
    expect(after.slides).toEqual(before.slides);
    expect(after.defaultMasterLayoutId).toBe(before.defaultMasterLayoutId);
    expect(ui.canvas.state.slideId).toBe(after.masters![1]!.id);
    expect(thumb("マスター「外部デザイン」").getAttribute("aria-current")).toBe("true");
    ui.canvas.undo();
    expect(deck()).toEqual(before);
    expect(root.querySelector('.pg-designs [aria-label="マスター「外部デザイン」"]')).toBeNull();
    ui.canvas.redo();
    expect(deck()).toEqual(after);
  });

  it("get IDs that the history does not hold after an undo", async () => {
    setup(files(async () => ({ deck: named(), images: {} })));
    await take();
    const { id } = deck().masters![1]!;
    ui.canvas.undo();
    leave();
    await take();
    expect(deck().masters![1]!.id).not.toBe(id);
  });

  it("change nothing while one of their images is missing", async () => {
    const source = createDeck();
    source.assets = [{ id: "image", kind: "image", uri: "asset:image", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 }];
    source.masters![0]!.elements.push(createImage("logo", "image", createFrame(0, 0, 100, 100)));
    setup(files(async () => ({ deck: source, images: {} })));
    const before = deck();
    openImport();
    browse();
    await vi.waitFor(() => expect(dialog().querySelector('[aria-label="取り込む: 標準マスター"]')).not.toBeNull());
    choose("取り込む: 標準マスター");
    button(dialog(), "選んだマスターを取り込む").click();
    await vi.waitFor(() => expect(ui.notice?.text).toContain("この文書のマスターは取り込めませんでした"));
    // Only a child of the window itself lies above all of it.
    expect(dialog().querySelector(":scope > .pg-notices > .pg-notice-error")).not.toBeNull();
    dialog().close();
    expect(deck()).toEqual(before);
    expect(root.querySelector(".pg-workspace > .pg-notices > .pg-notice-error")).not.toBeNull();
  });

  it("fit the slides of the document, also from a file with slides of another size", async () => {
    const source = named();
    source.slideSize = { cx: source.slideSize.cx * 2, cy: source.slideSize.cy * 2 };
    setup(files(async () => ({ deck: source, images: {} })));
    await take();
    const [x, original] = [deck().masters![1]!, source.masters![0]!].map((master) => master.elements[0]!.frame.x);
    expect(x).toBe(original! / 2);
  });

  it("need a file that has some, and none come in after the window was closed", async () => {
    const load = vi.fn(
      async (): Promise<{ deck: Deck; images: Record<string, Uint8Array> } | undefined> => ({
        deck: createEmptyDeck(),
        images: {},
      }),
    );
    setup(files(load));
    const before = deck();
    openImport();
    browse();
    await vi.waitFor(() => expect(ui.notice?.text).toContain("マスターのある文書を選んでください"));
    load.mockResolvedValueOnce(undefined);
    browse();
    await vi.waitFor(() => expect(dialog().querySelector('[role="status"]')!.textContent).toBe("ファイルの選択をキャンセルしました。"));
    let resolve!: (value: { deck: Deck; images: Record<string, Uint8Array> }) => void;
    load.mockImplementationOnce(
      () =>
        new Promise((done) => {
          resolve = done;
        }),
    );
    browse();
    button(dialog(), "閉じる").click();
    resolve({ deck: createDeck(), images: {} });
    await Promise.resolve();
    expect(dialog()).toBeNull();
    expect(deck()).toEqual(before);
  });
});

it("selects no graphics of a master on a slide, and does not write the prompt of an empty placeholder into the text", () => {
  const root = setup(),
    logo = root.querySelector<HTMLElement>('.pg-canvas [data-element-id="logo"]')!;
  expect(logo.dataset.masterGraphic).toBe("true");
  logo.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true }));
  expect(ui.canvas.state.selection).toEqual([]);
  const slot = ui.canvas.editor.deck.slides[0]!.elements[0]!;
  expect(root.querySelector(".pg-canvas .cx-placeholder-prompt")?.textContent?.replace(/\u200b/g, "")).toBe("タイトルを入力");
  ui.canvas.editor.transact({ operations: setPlainText(ui.canvas.editor.deck, { elementId: slot.id }, "Body") });
  expect(root.querySelector(".pg-canvas .cx-placeholder-prompt")).toBeNull();
  expect(root.querySelector('.pg-canvas [data-element-id="logo"]')).toBe(logo);
});
it("folds a section without a change of the document, and keeps its slides when the section goes", () => {
  const root = setup();
  ui.canvas.editor.transact({
    operations: [{ type: "setDeckProps", props: { sections: [{ id: "sec", name: "本編", slideIds: ["s"] }] } }],
  });
  const before = ui.canvas.editor.deck,
    header = root.querySelector<HTMLButtonElement>(".pg-section-title")!;
  header.click();
  expect(root.querySelector<HTMLButtonElement>(".pg-thumb")!.hidden).toBe(true);
  expect(ui.canvas.editor.deck).toBe(before);
  header.click();
  expect(root.querySelector<HTMLButtonElement>(".pg-thumb")!.hidden).toBe(false);
  root.querySelector(".pg-section-header")!.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true }));
  button(root, "セクションを解除（スライドは残す）").click();
  expect(ui.canvas.editor.deck.slides).toHaveLength(1);
  expect(ui.canvas.editor.deck.sections).toBeUndefined();
});

it("copies a placeholder of a slide to another one without its layout, in a document with sections", async () => {
  const { encodeElements, decodeElements } = await import("../../canvas/src/element-clipboard.ts");
  setup();
  ui.canvas.editor.transact({
    operations: [
      { type: "insertSlide", index: 1, slide: createSlide("second") },
      { type: "setDeckProps", props: { sections: [{ id: "sec", name: "本編", slideIds: ["s", "second"] }] } },
    ],
  });
  const id = ui.canvas.editor.deck.slides[0]!.elements[0]!.id;
  const text = encodeElements(ui.canvas.editor.deck, [id], {}),
    copy = decodeElements(ui.canvas.editor.deck, "second", text);
  expect(ui.canvas.editor.transact({ operations: copy.operations }).ok).toBe(true);
  expect(ui.canvas.editor.deck.slides[1]!.elements[0]!.placeholder).toBeUndefined();
  expect(ui.canvas.editor.deck.sections![0]!.slideIds).toEqual(["s", "second"]);
});

it("shows a layout with its master in the list, the panel and the bar, and goes back to the slide from before", () => {
  setupStandard();
  ui.canvas.editor.transact({ operations: addSlide(deck(), "second", 1) });
  ui.canvas.selectSlide(1);
  const list = root.querySelector<HTMLElement>(".pg-slides")!;
  edit();
  const layout = deck().masterLayouts![0]!;
  expect(ui.canvas.state).toMatchObject({ slideId: layout.id, design: { backTo: "second" } });
  expect(list.hidden).toBe(true);
  expect([...root.querySelectorAll(".pg-designs .pg-thumb")].map((node) => node.getAttribute("aria-label"))).toEqual([
    "マスター「標準マスター」",
    "レイアウト「タイトルと本文」（既定）",
    "レイアウト「左右比較」",
    "レイアウト「画像と説明」",
    "レイアウト「セクション見出し」",
    "レイアウト「タイトルのみ」",
    "レイアウト「白紙」",
  ]);
  expect(thumb("レイアウト「タイトルと本文」（既定）").getAttribute("aria-current")).toBe("true");
  expect(root.querySelector(".pg-way-back")!.textContent).toContain("マスター編集タイトルと本文");
  expect(root.querySelector(".pg-slide-position")!.textContent).toBe("レイアウト 1 / 6");
  expect(effect()).toBe("ここで変えると、このレイアウトの2枚が変わる");
  leave();
  expect(ui.canvas.state).toMatchObject({ slideId: "second", design: null });
  expect(list.hidden).toBe(false);
  expect(root.querySelector(".pg-designs")!.childElementCount).toBe(0);
  expect(root.querySelector(".pg-slide-position")!.textContent).toBe("2 / 2");
});

it("has one main button on the screen, which is the way back while a layout shows", () => {
  setup();
  const main = () =>
    [...root.querySelectorAll<HTMLElement>(".pg-primary")].filter((node) => !node.closest("[hidden]")).map((node) => node.textContent);
  expect(main()).toEqual(["発表"]);
  edit();
  expect(main()).toEqual(["編集に戻る"]);
  leave();
  expect(main()).toEqual(["発表"]);
});

it("opens from a placeholder of a slide at the one of its layout, and from the settings of the document at a master", () => {
  setupStandard();
  const [title] = deck().slides[0]!.elements;
  ui.canvas.select([title!.id]);
  press(root.querySelector(".pg-canvas")!, "F10", { shiftKey: true });
  item("レイアウトを編集").click();
  expect(ui.canvas.state).toMatchObject({ slideId: deck().masterLayouts![0]!.id, selection: [title!.placeholder!.sourceId] });
  leave();
  scope("文書");
  button(root, "マスターを編集").click();
  expect(ui.canvas.state).toMatchObject({ slideId: deck().masters![0]!.id, selection: [] });
});

it("leaves with the last Escape, after the selection", () => {
  setup();
  edit();
  const canvas = root.querySelector<HTMLElement>(".pg-canvas")!;
  ui.canvas.select([deck().masterLayouts![0]!.elements[0]!.id]);
  canvas.focus();
  press(canvas, "Escape");
  expect(ui.canvas.state.selection).toEqual([]);
  expect(ui.canvas.state.design).not.toBeNull();
  press(canvas, "Escape");
  expect(ui.canvas.state.design).toBeNull();
});

it("changes the slides of a layout at once, and takes each change back with the ordinary undo", () => {
  setup();
  const before = deck();
  edit();
  const add = (label: string) => {
    button(root, "入力枠").click();
    item(label).click();
  };
  add("本文");
  const placeholder = deck().masterLayouts![0]!.elements.at(-1)!;
  expect(placeholder.placeholder?.kind).toBe("body");
  expect(ui.canvas.state.selection).toEqual([placeholder.id]);
  expect(deck().slides[0]!.elements).toHaveLength(2);
  add("画像");
  expect(deck().slides[0]!.elements).toHaveLength(3);
  button(root, "入力枠").click();
  expect(item("タイトル").disabled).toBe(true);
  expect(item("タイトル").title).toBe("このレイアウトにはもうあります");
  press(item("本文"), "Escape");
  ui.canvas.undo();
  ui.canvas.undo();
  expect(deck()).toEqual(before);
  expect(ui.canvas.state.slideId).toBe("l");
  ui.canvas.redo();
  expect(deck().slides[0]!.elements).toHaveLength(2);
});

it("counts the slides that a change of the selected placeholder reaches", () => {
  setupStandard();
  ui.canvas.editor.transact({ operations: addSlide(deck(), "second", 1) });
  const [, body] = deck().slides[0]!.elements;
  ui.canvas.editor.transact({ operations: [{ type: "deleteElement", elementId: body!.id }] });
  edit();
  expect(effect()).toBe("ここで変えると、このレイアウトの2枚が変わる");
  ui.canvas.select([deck().masterLayouts![0]!.elements[1]!.id]);
  expect(effect()).toBe("ここで変えると、このレイアウトの2枚のうち1枚が変わる");
  choose("レイアウト「白紙」");
  expect(effect()).toBe("このレイアウトのスライドはない");
  choose("マスター「標準マスター」");
  expect(effect()).toBe("ここで変えると、このマスターの2枚が変わる");
});

it("draws the pictures of a master and its layouts again when its theme changes, and those of another master stay", async () => {
  setup();
  const mark = (id: string) => ({
    ...createShape(id, "rect", createFrame(0, 0, 100000, 100000)),
    fill: { kind: "solid" as const, color: { kind: "theme" as const, value: "accent1" as const } },
  });
  const [master] = deck().masters!;
  ui.canvas.editor.transact({ operations: upsertSlideMaster(deck(), { ...master!, elements: [mark("mark"), ...master!.elements] }) });
  const other = { id: "other", name: "別マスター", theme: deck().theme, background: master!.background, elements: [mark("other-mark")] };
  ui.canvas.editor.transact({ operations: upsertSlideMaster(deck(), other) });
  edit();
  const drawn = (id: string) => root.querySelector(`[data-design-id="${id}"] [data-element-id$="mark"]`);
  await vi.waitFor(() => expect(["m", "l", "other"].map(drawn)).not.toContain(null));
  const first = drawn("other")!;
  const { outerHTML } = first;
  choose("マスター「標準」");
  change("アクセント 1", "#123456");
  await vi.waitFor(() => {
    expect(drawn("m")!.outerHTML).toContain("rgb(18 52 86)");
    expect(drawn("l")!.outerHTML).toContain("rgb(18 52 86)");
  });
  expect(drawn("other")).toBe(first);
  expect(first.outerHTML).toBe(outerHTML);
});

it("changes the colors and the fonts of one master only", async () => {
  setup();
  ui.canvas.editor.transact({
    operations: upsertSlideMaster(deck(), {
      id: "other",
      name: "別マスター",
      background: createSlide("blank").background,
      elements: [],
    }),
  });
  const before = deck();
  edit();
  scope("マスター");
  expect(ui.canvas.state.slideId).toBe("m");
  change("アクセント 1", "#123456");
  const font = root.querySelector<HTMLSelectElement>('[aria-label="本文 日本語フォント"]')!;
  await vi.waitFor(() => expect(font.getAttribute("aria-busy")).toBe("false"));
  const value = [...font.options].find((o) => o.value && o.value !== before.theme.fonts.minor.eastAsian)!.value;
  change("本文 日本語フォント", value);
  choose("マスター「別マスター」");
  await vi.waitFor(() =>
    expect(root.querySelector<HTMLInputElement>('[aria-label="アクセント 1"]')!.value.toUpperCase()).toBe(
      `#${before.theme.colors.accent1}`,
    ),
  );
  expect(deck().theme).toEqual(before.theme);
  expect(deck().masters![1]).toEqual(before.masters![1]);
  const theme = slideTheme(deck(), deck().slides[0]!);
  expect(theme.colors.accent1).toBe("123456");
  expect(theme.fonts.minor.eastAsian).toBe(value);
  ui.canvas.undo();
  ui.canvas.undo();
  expect(deck()).toEqual(before);
});

describe("the menu of the list", () => {
  it("opens for the one under the pointer or the focus, and gives the focus back", () => {
    setupStandard();
    edit();
    expect(menu("レイアウト「左右比較」").getAttribute("aria-label")).toBe("レイアウトの操作");
    expect(thumb("レイアウト「左右比較」").getAttribute("aria-current")).toBe("true");
    press(root.querySelector('[role="menu"]')!, "Escape");
    choose("マスター「標準マスター」");
    thumb("マスター「標準マスター」").focus();
    press(thumb("マスター「標準マスター」"), "F10", { shiftKey: true });
    expect(root.querySelector('[role="menu"]')!.getAttribute("aria-label")).toBe("マスターの操作");
    press(root.querySelector('[role="menu"]')!, "Escape");
    expect(document.activeElement).toBe(thumb("マスター「標準マスター」"));
  });

  it("duplicates, reorders, renames and deletes layouts, each in one step", () => {
    setupStandard();
    const before = deck();
    const names = () => deck().masterLayouts!.map(({ name }) => name);
    edit();
    menu("レイアウト「左右比較」");
    item("複製").click();
    expect(names().slice(0, 4)).toEqual(["タイトルと本文", "左右比較", "左右比較のコピー", "画像と説明"]);
    const copy = thumb("レイアウト「左右比較のコピー」");
    expect(copy.getAttribute("aria-current")).toBe("true");
    press(copy, "ArrowUp", { altKey: true });
    expect(names().slice(0, 3)).toEqual(["タイトルと本文", "左右比較のコピー", "左右比較"]);
    menu("レイアウト「左右比較のコピー」");
    item("名前を変更").click();
    const field = root.querySelector<HTMLInputElement>('.pg-designs [aria-label="レイアウト名"]')!;
    field.value = "二つの列";
    press(field, "Enter");
    expect(names()[1]).toBe("二つの列");
    expect(document.activeElement).toBe(thumb("レイアウト「二つの列」"));
    menu("レイアウト「二つの列」");
    item("削除").click();
    expect(names()).toEqual(before.masterLayouts!.map(({ name }) => name));
    for (let i = 0; i < 4; i++) ui.canvas.undo();
    expect(deck()).toEqual(before);
  });

  it("deletes a master with its layouts, and shows the master before it", () => {
    setupStandard();
    edit();
    button(root, "マスターを追加").click();
    item("標準マスターを追加").click();
    expect(deck().masters).toHaveLength(2);
    expect(deck().masterLayouts).toHaveLength(12);
    const id = ui.canvas.state.slideId;
    expect(id).toBe(deck().masters![1]!.id);
    root
      .querySelector(`[data-design-id="${id}"] .pg-thumb`)!
      .dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true }));
    item("マスターとレイアウト6個を削除").click();
    expect(deck().masters).toHaveLength(1);
    expect(deck().masterLayouts).toHaveLength(6);
    expect(ui.canvas.state.slideId).toBe(deck().masters![0]!.id);
  });

  it("says why it does not delete what slides use, or the default layout", () => {
    setupStandard();
    ui.canvas.editor.transact({ operations: addSlide(deck(), "second", 1, deck().masterLayouts![1]!.id) });
    edit();
    const reason = (label: string) => {
      expect(item(label).disabled).toBe(true);
      return item(label).title;
    };
    menu("レイアウト「左右比較」");
    expect(reason("削除")).toContain("スライド1枚が使っています");
    press(root.querySelector('[role="menu"]')!, "Escape");
    ui.canvas.editor.transact({ operations: [{ type: "deleteSlide", slideId: "first" }] });
    menu("レイアウト「タイトルと本文」（既定）");
    expect(reason("既定にする")).toBe("既定のレイアウトです");
    expect(reason("削除")).toContain("ほかのレイアウトを既定にすると消せます");
    press(root.querySelector('[role="menu"]')!, "Escape");
    menu("マスター「標準マスター」");
    expect(reason("マスターとレイアウト6個を削除")).toContain("スライド1枚が使っています");
  });

  it("sets the layout of new slides, which no other choice of a layout changes", () => {
    setupStandard();
    const { slides } = deck();
    edit();
    menu("レイアウト「左右比較」");
    item("既定にする").click();
    expect(deck().slides).toEqual(slides);
    const id = deck().defaultMasterLayoutId;
    expect(id).toBe(deck().masterLayouts![1]!.id);
    leave();
    button(root, "レイアウトから追加").click();
    root.querySelector<HTMLElement>('.pg-layout-popover [aria-label="白紙"]')!.click();
    expect(deck().slides[1]!.elements).toEqual([]);
    expect(deck().defaultMasterLayoutId).toBe(id);
  });
});

it("makes a master and a layout in a document without any, and leaves the slides as they are", () => {
  const empty = createEmptyDeck();
  empty.slides.push(createSlide("s"));
  start(empty);
  scope("文書");
  button(root, "標準マスターを追加").click();
  expect(ui.canvas.state.slideId).toBe(deck().masters![0]!.id);
  button(root, "マスターを追加").click();
  item("マスターを追加").click();
  expect(ui.canvas.state.slideId).toBe(deck().masters![1]!.id);
  button(root, "レイアウトを追加").click();
  const layout = deck().masterLayouts!.at(-1)!;
  expect(ui.canvas.state.slideId).toBe(layout.id);
  leave();
  expect(deck().slides).toEqual(empty.slides);
  scope("スライド1");
  button(root, "レイアウトを変更").click();
  root.querySelector<HTMLElement>('.pg-layout-popover [aria-label="新しいレイアウト"]')!.click();
  expect(deck().slides[0]!.masterLayoutId).toBe(layout.id);
});

it("opens the masters of a document without slides, and adds its first slide after that", () => {
  start(createDeck());
  button(root, "マスターを編集").click();
  expect(ui.canvas.state).toMatchObject({ slideId: deck().masters![0]!.id, design: { backTo: null } });
  leave();
  expect(ui.canvas.state.slideId).toBeNull();
  button(root, "レイアウトから追加").click();
  root.querySelector<HTMLElement>('.pg-layout-popover [aria-label="白紙"]')!.click();
  expect(deck().slides).toHaveLength(1);
  expect(ui.canvas.state.slideId).toBe(deck().slides[0]!.id);
  ui.canvas.undo();
  expect(deck().slides).toEqual([]);
});

it("changes the format and the prompt of one level of the text, and stores no sample text", () => {
  setupStandard();
  edit();
  const layout = deck().masterLayouts![0]!;
  const id = layout.elements.find(({ placeholder }) => placeholder?.kind === "body")!.id;
  const text = () => {
    const found = deck().masterLayouts![0]!.elements.find((el) => el.id === id);
    if (found?.type !== "shape") throw new Error("The layout has no body.");
    return found.text!;
  };
  ui.canvas.select([id]);
  const level = () => root.querySelector<HTMLSelectElement>('[aria-label="書式と案内の文を編集する段"]')!;
  expect(level().options).toHaveLength(9);
  change("書式と案内の文を編集する段", "2");
  expect(level().value).toBe("2");
  ui.canvas.text.format({ size: 2500 });
  expect(text().paragraphs.map((p) => p.endStyle.size)).toEqual([1800, 1800, 2500, 1800, 1800, 1800, 1800, 1800, 1800]);
  expect(text().paragraphs.every((p) => p.inlines.length === 0)).toBe(true);
  ui.canvas.text.format({}, { bullet: { kind: "char", char: "•", size: 100000 } });
  const beforeRemoval = deck();
  ui.canvas.text.format({}, { bullet: { kind: "none" } });
  expect(text().paragraphs.map((p) => p.level)).toEqual([0, 1, 2, 3, 4, 5, 6, 7, 8]);
  // The level stays the chosen one, and its text goes back to where the mark was.
  expect(text().paragraphs[2]).toMatchObject({ bullet: { kind: "none" }, marginLeft: 457200, indent: 0 });
  ui.canvas.undo();
  expect(deck()).toEqual(beforeRemoval);
  change("案内の文", "補足");
  expect(text().paragraphs[2]!.inlines).toMatchObject([{ text: "補足" }]);
  expect(text().paragraphs[0]!.inlines).toEqual([]);
});

it("leaves the state when another document opens, and keeps it for an update of the same document", () => {
  setup();
  edit();
  const other = createDeck();
  other.masters![0]!.name = "Other";
  ui.replaceDocument(other, {});
  expect(ui.canvas.state.design).toBeNull();
  expect(root.querySelector<HTMLElement>(".pg-way-back")!.hidden).toBe(true);
  expect(root.querySelector<HTMLElement>(".pg-designs")!.hidden).toBe(true);
  scope("文書");
  button(root, "マスターを編集").click();
  button(root, "マスターを追加").click();
  item("マスターを追加").click();
  const { slideId } = ui.canvas.state;
  ui.replaceDocument(deck(), {}, { preserveView: true });
  expect(ui.canvas.state.slideId).toBe(slideId);
  expect(deck().masters!.map((master) => master.name)).toEqual(["Other", "新しいマスター"]);
});

describe("while a layout is open", () => {
  it("shows what others change on it and on its slides, beside the work of the person", () => {
    setup();
    edit();
    choose("レイアウト「タイトル」");
    const title = deck().masterLayouts![0]!.elements[0]!;
    ui.canvas.execute(
      [{ type: "setElementProps", elementId: title.id, props: { frame: { ...title.frame, x: title.frame.x + 1000 } } }],
      "Move",
    );
    others((deck) => [
      { type: "setSlideProps", slideId: "s", props: { notes: "By others" } },
      { type: "setDeckProps", props: { masterLayouts: deck.masterLayouts!.map((layout) => ({ ...layout, name: "By others" })) } },
    ]);
    expect(ui.canvas.state.slideId).toBe("l");
    expect(root.querySelector(".pg-design-title")!.textContent).toBe("By others");
    expect(thumb("レイアウト「By others」")).not.toBeNull();
    expect(deck().masterLayouts![0]!.elements[0]!.frame.x).toBe(title.frame.x + 1000);
    expect(deck().slides[0]!.notes).toBe("By others");
  });

  it("shows its master when others delete it, and the next undo of the person still works", () => {
    setupStandard();
    edit();
    choose("レイアウト「左右比較」");
    const { id, elements } = deck().masterLayouts![1]!;
    ui.canvas.execute([{ type: "deleteElement", elementId: elements[0]!.id }], "Delete");
    others((deck) => deleteMasterLayout(deck, id));
    expect(ui.canvas.state).toMatchObject({ slideId: deck().masters![0]!.id, design: { backTo: "first" } });
    expect(root.querySelector(".pg-slide-position")!.textContent).toBe("マスター 1 / 1");
    ui.canvas.undo();
    expect(deck().masterLayouts!.find((layout) => layout.id === id)).toBeDefined();
    leave();
    expect(ui.canvas.state.slideId).toBe("first");
  });

  it("shows the slide that an undo changes", () => {
    setup();
    ui.canvas.execute([{ type: "setSlideProps", slideId: "s", props: { hidden: true } }], "Hide");
    edit();
    ui.canvas.undo();
    expect(ui.canvas.state).toMatchObject({ slideId: "s", design: null });
    expect(root.querySelector<HTMLElement>(".pg-way-back")!.hidden).toBe(true);
    ui.canvas.redo();
    expect(deck().slides[0]!.hidden).toBe(true);
  });
});
