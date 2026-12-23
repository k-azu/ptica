// @vitest-environment happy-dom
// The comparison of a change of an agent with the document: its cards, the one-slide view, taking parts back, and how it
// follows the document while the editor behind it is locked.

import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type TextBody,
} from "@ptica/extension-office/model";
import { afterEach, expect, it, vi } from "vitest";
import { type EditedByAi, editedByAi } from "../../../../tests/fixtures/edited-by-ai.ts";

let root: HTMLElement;
let app: EditedByAi;
afterEach(() => {
  vi.restoreAllMocks();
  app?.ui.dispose();
  document.body.replaceChildren();
});

const textBody = (text: string) => createTextBody([createParagraph([createTextRun(text)])]);
const textBox = (id: string, text: string, y = 0) => createTextBox(id, createFrame(0, y, 3000000, 600000), textBody(text));

function setup(change: (deck: ReturnType<typeof createEmptyDeck>) => void = () => {}): void {
  const deck = createEmptyDeck();
  deck.slides = [createSlide("s1", [textBox("s1-text", "一枚目")]), createSlide("s2", [textBox("s2-text", "二枚目")])];
  change(deck);
  root = document.body.appendChild(document.createElement("div"));
  app = editedByAi(root, deck);
}
const canvas = () => app.ui.canvas;
const deck = () => canvas().editor.deck;

/** An agent's write, which the person then looks at. */
async function look(edits: readonly unknown[], about: Parameters<EditedByAi["write"]>[1] = {}): Promise<string> {
  const id = await app.write(edits, about);
  root.querySelector<HTMLButtonElement>(`.pg-change-card[data-change="${id}"] button`)!.click();
  await app.settle();
  return id;
}

const notes = (slideId: string, text: string) => ({ type: "setSpeakerNotes", slideId, text });
const write = (elementId: string, text: string) => ({ type: "setPlainText", elementId, text });
const pane = () => root.querySelector<HTMLElement>(".pg-compare-pane")!;
const details = () => root.querySelector<HTMLElement>(".pg-compare-details")!;
const cardOf = (part: string) => root.querySelector<HTMLElement>(`.pg-compare-card[data-part="${part}"]`)!;
const cards = () =>
  [...root.querySelectorAll<HTMLElement>(".pg-compare-card")].map((card) => ({
    title: card.querySelector(".pg-compare-card-title")!.textContent,
    end: [...card.querySelectorAll(".pg-compare-card-end > *")].map((node) => node.textContent),
    outlined: [...card.querySelectorAll<HTMLElement>(".pg-compare-changed")].map((node) => node.dataset.elementId),
  }));
const rowsOf = (scope: ParentNode) =>
  [...scope.querySelectorAll<HTMLElement>(".pg-compare-rows:not([hidden]) .pg-compare-row")].map((row) => row.textContent);
const allRows = () => [...root.querySelectorAll(".pg-compare-card .pg-compare-row")].map((row) => row.textContent);
const buttonIn = (scope: ParentNode, label: string) =>
  [...scope.querySelectorAll<HTMLButtonElement>("button:not([hidden])")].find(
    (b) => (b.getAttribute("aria-label") ?? b.textContent) === label,
  )!;
const press = (key: string, target: Element = pane(), init: KeyboardEventInit = {}) =>
  target.dispatchEvent(new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true, ...init }));
const tab = (label: string) => [...root.querySelectorAll<HTMLButtonElement>(".pg-tab")].find((t) => t.textContent === label)!;
const sized = (width: number) =>
  ({ width, height: 800, top: 0, left: 0, right: width, bottom: 800, x: 0, y: 0, toJSON: () => ({}) }) as DOMRect;
const THIS_SLIDE = "このスライドを元に戻す";
const WARNING = "あとの編集も消えることがあります";

it("shows each part before and now with its own button, and says beside the slides what the change is for", async () => {
  setup();
  await look([write("s1-text", "書き直した"), notes("s2", "ノート")], {
    title: "期限を入れる",
    request: "期限を入れて",
    summary: "二枚に入れました",
  });
  expect(root.querySelector(".pg-compare-bar")!.textContent).toBe("AI の変更期限を入れる変更箇所を囲む");
  expect(cards()).toEqual([
    { title: "スライド1「書き直した」", end: [THIS_SLIDE], outlined: ["s1-text"] },
    { title: "スライド2「二枚目」", end: [THIS_SLIDE], outlined: [] },
  ]);
  const [before, now] = [...cardOf("slide:s1").querySelectorAll("figure")];
  expect([before!.querySelector("figcaption")!.textContent, now!.querySelector("figcaption")!.textContent]).toEqual(["変更前", "今"]);
  expect(before!.querySelector(".cx-slide")!.textContent).toContain("一枚目");
  expect(now!.querySelector(".cx-slide")!.textContent).toContain("書き直した");
  expect(details().parentElement).toBe(app.ui.aside);
  expect(details().textContent).toBe(
    "期限を入れる元に戻した依頼「期限を入れて」続きを読むAI の説明二枚に入れました続きを読むあとの編集も消えることがありますすべて元に戻す閉じる",
  );
  const shown = [...details().querySelectorAll<HTMLElement>("button, .pg-pill, .pg-compare-warning")].filter((node) => !node.hidden);
  expect(shown.map((node) => node.textContent)).toEqual(["すべて元に戻す", "閉じる"]);
  // The buttons of the cards say the same, so a screen reader reads the name of the part with each.
  expect(document.getElementById(buttonIn(cardOf("slide:s2"), THIS_SLIDE).getAttribute("aria-describedby")!)!.textContent).toContain(
    "スライド2",
  );
});

it("takes one part back and marks its card, keeps the other, and follows the undo of that", async () => {
  setup();
  await look([write("s1-text", "書き直した"), write("s2-text", "これも")]);
  buttonIn(cardOf("slide:s2"), THIS_SLIDE).focus();
  buttonIn(cardOf("slide:s2"), THIS_SLIDE).click();
  await app.settle();
  expect(cards()).toEqual([
    { title: "スライド1「書き直した」", end: [THIS_SLIDE], outlined: ["s1-text"] },
    { title: "スライド2「二枚目」", end: ["元に戻した"], outlined: [] },
  ]);
  const pair = [...cardOf("slide:s2").querySelectorAll(".cx-slide")].map((slide) => slide.textContent);
  expect(pair[0]).toBe(pair[1]);
  expect(buttonIn(cardOf("slide:s2"), "変更 1件")).toBeUndefined();
  // The button is gone, and the card that says so has the focus. Its name tells a screen reader both.
  const card = cardOf("slide:s2");
  expect(document.activeElement).toBe(card);
  const name = card.getAttribute("aria-labelledby")!.split(" ");
  expect(name.map((id) => document.getElementById(id)!.textContent)).toEqual(["スライド2「二枚目」", "元に戻した"]);
  press("h", card);
  expect(pane().dataset.outlines).toBe("hidden");
  canvas().undo();
  await app.settle();
  expect(cards()[1]).toEqual({ title: "スライド2「これも」", end: [THIS_SLIDE], outlined: ["s2-text"] });
});

it("takes the whole change back from the details, and stays open to say so", async () => {
  setup();
  const id = await look([write("s1-text", "書き直した"), notes("s2", "ノート")]);
  buttonIn(details(), "すべて元に戻す").click();
  await app.settle();
  expect([deck().slides[0]!.elements[0], deck().slides[1]!.notes]).toMatchObject([{ text: textBody("一枚目") }, ""]);
  expect(root.dataset.comparing).toBe(id);
  expect(cards().map(({ end }) => end)).toEqual([["元に戻した"], ["元に戻した"]]);
  expect(buttonIn(details(), "すべて元に戻す")).toBeUndefined();
  expect(details().querySelector<HTMLElement>(".pg-pill")!.hidden).toBe(false);
  buttonIn(details(), "閉じる").click();
  expect(root.dataset.comparing).toBeUndefined();
});

it("warns beside each button that would take a later edit back too, and never blocks it", async () => {
  setup();
  const id = await app.write([write("s1-text", "書き直した"), write("s2-text", "これも")]);
  canvas().execute([{ type: "setElementProps", elementId: "s1-text", props: { text: textBody("書き直して、人が直した") } }] as never);
  await app.settle();
  root.querySelector<HTMLButtonElement>(`.pg-change-card[data-change="${id}"] button`)!.click();
  await app.settle();
  expect(cards().map(({ end }) => end)).toEqual([[WARNING, THIS_SLIDE], [THIS_SLIDE]]);
  const all = buttonIn(details(), "すべて元に戻す");
  const warning = document.getElementById(all.getAttribute("aria-describedby")!)!;
  expect([warning.textContent, warning.hidden]).toEqual([WARNING, false]);
  const describing = buttonIn(cardOf("slide:s1"), THIS_SLIDE).getAttribute("aria-describedby")!.split(" ");
  expect(describing.map((id) => document.getElementById(id)!.textContent)).toContain(WARNING);
  buttonIn(cardOf("slide:s1"), THIS_SLIDE).click();
  await app.settle();
  expect(deck().slides[0]!.elements[0]).toMatchObject({ text: textBody("一枚目") });
  expect(warning.hidden).toBe(true);
});

it("names what the button of an added, a deleted and a moved slide, and of the theme takes back", async () => {
  setup((deck) => deck.slides.push(createSlide("s3", [textBox("s3-text", "三枚目")]), createSlide("s4")));
  const added = createSlide("new", [textBox("new-text", "足した")]);
  await look([
    { type: "insertSlide", index: 4, slide: added },
    { type: "deleteSlide", slideId: "s4" },
  ]);
  const labels = () => cards().map(({ title, end }) => [title, ...end]);
  expect(labels()).toEqual([
    ["スライド4", "削除を元に戻す"],
    ["スライド4「足した」", "追加を元に戻す"],
  ]);
  expect([...root.querySelectorAll(".pg-compare-empty")].map((node) => node.textContent)).toEqual([
    "（削除したスライド）",
    "（新しいスライド）",
  ]);
  buttonIn(cardOf("slide:new"), "追加を元に戻す").click();
  await app.settle();
  // The slide is in neither document, so the card only names it.
  expect(labels()[1]).toEqual(["スライド「足した」", "元に戻した"]);
  expect(cardOf("slide:new").querySelector("figure")).toBeNull();
  await look([{ type: "moveSlide", slideId: "s2", index: 0 }], { title: "並べ替える" });
  expect(labels()).toEqual([["スライドの順序", "順序を元に戻す"]]);
  await look([{ type: "setDeckProps", props: { theme: { ...deck().theme, colors: { ...deck().theme.colors, accent1: "FF0000" } } } }]);
  expect(labels()).toEqual([["テーマ", "この変更を元に戻す"]]);
});

it("names the slides that change together, and what each line speaks of", async () => {
  setup((deck) => {
    deck.slides.push(createSlide("s3", [textBox("s3-text", "三枚目")]));
  });
  const labels = () => cards().map(({ title, end }) => [title, ...end]);
  // The slide that moves also gets another text, so the part is more than an order.
  await look([{ type: "moveSlide", slideId: "s3", index: 0 }, write("s3-text", "結論"), notes("s1", "別のノート")]);
  expect(labels()).toEqual([
    ["スライド1「結論」 ・ スライドの順序", "まとめて元に戻す"],
    ["スライド2「一枚目」", THIS_SLIDE],
  ]);
  buttonIn(cardOf("slide:s3+order"), "まとめて元に戻す").click();
  await app.settle();
  // What was taken back keeps the name that told what it was.
  expect(labels()[0]).toEqual(["スライド1「結論」 ・ スライドの順序", "元に戻した"]);
  press("Escape");

  // An element that moves to another slide ties the two slides together.
  await look([
    { type: "moveElement", elementId: "s2-text", slideId: "s1", parentId: null, index: 1 },
    write("s1-text", "まとめ"),
    { type: "setDeckProps", props: { sections: [{ id: "all", name: "全部", slideIds: ["s1", "s2", "s3"] }] } },
  ]);
  expect(labels()).toEqual([
    ["スライド1「まとめ」 ・ スライド2", "まとめて元に戻す"],
    ["セクション", "この変更を元に戻す"],
  ]);
  const card = cardOf("slide:s1+slide:s2");
  card.querySelector<HTMLButtonElement>("button[aria-expanded]")!.click();
  expect(rowsOf(card)).toEqual(["スライド1テキストの文字一枚目→まとめ", "スライド1テキストの追加二枚目", "スライド2テキストの削除二枚目"]);
  // One slide lists its own lines, which need no name.
  card.querySelector<HTMLButtonElement>(".pg-compare-open")!.click();
  const one = () => root.querySelector<HTMLElement>(".pg-compare-one")!;
  expect(rowsOf(one())).toEqual(["テキストの文字一枚目→まとめ", "テキストの追加二枚目"]);
  press("ArrowRight");
  expect(rowsOf(one())).toEqual(["テキストの削除二枚目"]);
});

it("does not call it a change of the sections when new slides join one with their layout", async () => {
  setup((deck) => {
    deck.sections = [{ id: "all", name: "全部", slideIds: ["s1", "s2"] }];
    deck.masters = [{ id: "m", name: "M", theme: deck.theme, elements: [], background: deck.slides[0]!.background }];
  });
  const layout = { id: "new", name: "特別", masterId: "m", elements: [], background: deck().slides[0]!.background };
  await look([
    { type: "upsertMasterLayout", layout },
    { type: "addSlide", id: "s3", masterLayoutId: "new" },
  ]);
  const [card, ...rest] = [...root.querySelectorAll(".pg-compare-card")];
  expect(rest).toEqual([]);
  expect(card!.querySelector(".pg-compare-card-title")!.textContent).toBe("スライド3（追加） ・ レイアウト");
  // The title says which slides are new, so the card has no mark for it.
  expect(card!.querySelector(".pg-pill")).toBeNull();
});

it("names three slides of a long part and counts the rest", async () => {
  setup((deck) => {
    for (const n of [3, 4, 5]) deck.slides.push(createSlide(`s${n}`));
    const layout = { id: "old", name: "元", elements: [], background: deck.slides[0]!.background, masterId: "m" };
    deck.masters = [{ id: "m", name: "M", theme: deck.theme, elements: [], background: deck.slides[0]!.background }] as never;
    deck.masterLayouts = [layout] as never;
  });
  const layout = { ...deck().masterLayouts![0]!, id: "new", name: "特別" };
  await look([
    { type: "upsertMasterLayout", layout },
    ...deck().slides.map(({ id }) => ({ type: "setSlideProps", slideId: id, props: { masterLayoutId: "new" } })),
  ]);
  expect(cards().map(({ title }) => title)).toEqual(["スライド1「一枚目」 ・ スライド2「二枚目」 ・ スライド3 ・ ほか2枚 ・ レイアウト"]);
});

it("does not list or outline the page number of a slide that only moved", async () => {
  setup((deck) => {
    const number = { ...textBox("s1-number", "1", 900000), pageNumber: { visible: true } };
    deck.slides[0]!.elements.push(number as never);
    deck.pageNumbering = { enabled: true, start: 1 };
  });
  await look([{ type: "moveSlide", slideId: "s2", index: 0 }]);
  expect(cards()).toEqual([{ title: "スライドの順序", end: ["順序を元に戻す"], outlined: [] }]);
  expect(allRows()).toEqual(["スライドの順序1 → 2→2 → 1"]);
});

it("shows a change of the look on the first slide that it reaches, beside the card of that slide", async () => {
  setup();
  const theme = { ...deck().theme, colors: { ...deck().theme.colors, accent1: "FF0000" } };
  await look([{ type: "setDeckProps", props: { theme } }, notes("s1", "ノート")]);
  const figures = (part: string) => [...cardOf(part).querySelectorAll("figcaption")].map((node) => node.textContent);
  expect(cards().map(({ title }) => title)).toEqual(["スライド1「一枚目」", "テーマ"]);
  expect([figures("slide:s1"), figures("deck")]).toEqual([
    ["変更前", "今"],
    ["変更前", "今"],
  ]);
  // The one-slide view of each card keeps to what the card shows.
  cardOf("deck").querySelector<HTMLButtonElement>(".pg-compare-open")!.click();
  const one = () => root.querySelector<HTMLElement>(".pg-compare-one")!;
  expect(rowsOf(one())).toEqual(["テーマ配色や書体の変更"]);
  expect(root.querySelector(".pg-compare-position")!.textContent).toBe("2 / 2");
  press("ArrowLeft");
  expect(rowsOf(one())).toEqual(["ノート（なし）→ノート"]);
  press("Escape");
  expect(document.activeElement?.closest(".pg-compare-card")).toBe(cardOf("slide:s1"));
  press("Escape");
  // The theme of a master is a theme too, and here no slide uses the master.
  const master = { id: "m", name: "M", theme, elements: [], background: deck().slides[0]!.background };
  canvas().execute([{ type: "setDeckProps", props: { masters: [master] } }] as never);
  await look([{ type: "setTheme", masterId: "m", colors: { accent1: "00FF00" } }], { title: "マスターの色" });
  expect(cards()).toEqual([{ title: "テーマ", end: ["この変更を元に戻す"], outlined: [] }]);
  expect(cardOf("deck").querySelector("figure")).toBeNull();
  press("Escape");
  // Sections and settings show on no slide.
  await look([{ type: "setDeckProps", props: { strictFirstAndLastChars: false } }], { title: "設定" });
  expect(cards()).toEqual([{ title: "文書の設定", end: ["この変更を元に戻す"], outlined: [] }]);
  expect(cardOf("deck").querySelector("figure")).toBeNull();
});

it("locks the editor while it shows and gives it back when it closes", async () => {
  setup();
  tab("ノート").click();
  await look([notes("s1", "はじめに")]);
  expect(tab("AI").getAttribute("aria-selected")).toBe("true");
  expect([tab("デザイン").disabled, tab("ノート").disabled]).toEqual([true, true]);
  expect(app.ui.aside.hasAttribute("data-comparing")).toBe(true);
  expect(root.querySelector<HTMLButtonElement>('button[aria-label="元に戻す"]')!.disabled).toBe(true);
  // An editing shortcut does not reach the canvas.
  const undo = vi.spyOn(canvas(), "undo");
  press("z", pane(), { ctrlKey: true });
  expect(undo).not.toHaveBeenCalled();
  press("Escape");
  expect(root.dataset.comparing).toBeUndefined();
  expect(app.ui.aside.hasAttribute("data-comparing")).toBe(false);
  expect(tab("デザイン").disabled).toBe(false);
  expect(tab("ノート").getAttribute("aria-selected")).toBe("true");
});

it("keeps the slide list and the menus from changing the document it hides", async () => {
  setup();
  canvas().select(["s1-text"]);
  canvas().clipboard.copySelection();
  canvas().copyFormat();
  await look([notes("s1", "一つ目")]);
  const before = deck();
  for (const label of ["スライドを追加", "スライドを複製", "スライドを削除", "要素を複製", "要素を貼り付け", "書式を貼り付け"]) {
    expect(buttonIn(root, label), label).toBeTruthy();
    buttonIn(root, label).click();
  }
  root.querySelector(".pg-thumb")!.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true }));
  expect(root.querySelector(".pg-context-menu:not([hidden])")).toBeNull();
  expect(deck()).toBe(before);
  expect(root.querySelector<HTMLElement>(".pg-slide-actions")!.inert).toBe(true);
  // The document menu's commands that change the document say they wait.
  expect(["別の資料からスライドを追加", "マスター編集"].map((label) => buttonIn(root, label).disabled)).toEqual([true, true]);
  press("Escape");
  expect(root.querySelector<HTMLElement>(".pg-slide-actions")!.inert).toBe(false);
  expect(buttonIn(root, "マスター編集").disabled).toBe(false);
  buttonIn(root, "スライドを追加").click();
  expect(deck().slides).toHaveLength(3);
});

it("keeps an image bullet whose file the person chose before it opened from changing the document under it", async () => {
  setup();
  canvas().select(["s1-text"]);
  let chooser: HTMLInputElement | undefined;
  vi.spyOn(HTMLInputElement.prototype, "click").mockImplementation(function (this: HTMLInputElement) {
    chooser = this;
  });
  vi.spyOn(HTMLImageElement.prototype, "decode").mockResolvedValue(undefined);
  vi.spyOn(HTMLImageElement.prototype, "naturalWidth", "get").mockReturnValue(4);
  vi.spyOn(HTMLImageElement.prototype, "naturalHeight", "get").mockReturnValue(4);
  const choose = () =>
    [...root.querySelectorAll<HTMLButtonElement>(".pg-properties button")].find((b) => b.textContent === "画像を箇条書きに使う…")!.click();
  const chosen = () => {
    const file = new File([new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10])], "bullet.png");
    Object.defineProperty(chooser, "files", { value: [file] });
    chooser!.onchange!(new Event("change"));
  };
  choose();
  expect(chooser?.type).toBe("file");
  await look([notes("s1", "一つ目")]);
  const before = deck();
  chosen();
  await new Promise((resolve) => setTimeout(resolve, 20));
  expect(deck()).toBe(before);
  expect(root.querySelector(".pg-status[data-error]")?.textContent).toBe("編集中の変換や AI の変更の確認を終えてください");
  // Once the comparison closes, the same choice applies.
  press("Escape");
  canvas().select(["s1-text"]);
  choose();
  chosen();
  await vi.waitFor(() => expect((deck().slides[0]!.elements[0] as { text: TextBody }).text.paragraphs[0]!.bullet.kind).toBe("image"));
});

it("gives the inspector back as it was, closed or open, wide or narrow", async () => {
  setup();
  const toggle = root.querySelector<HTMLButtonElement>('[data-panel-toggle="inspectorCollapsed"]')!;
  const tooltip = toggle.title;
  const size = vi.spyOn(root, "getBoundingClientRect").mockReturnValue(sized(1200));
  // Wide, with the panel closed: the comparison opens it for its details and closes it again.
  toggle.click();
  expect(root.dataset.inspectorCollapsed).toBe("true");
  await look([notes("s1", "一つ目")]);
  expect(root.dataset.inspectorCollapsed).toBe("false");
  expect(toggle.title).not.toBe(tooltip);
  press("Escape");
  expect([root.dataset.inspectorCollapsed, toggle.title]).toEqual(["true", tooltip]);
  // Narrow, where the panel would cover the slide: closing the comparison leaves it closed.
  size.mockReturnValue(sized(480));
  await look([notes("s1", "二つ目")]);
  expect(root.dataset.inspectorCollapsed).toBe("true");
  press("Escape");
  expect(root.dataset.inspectorCollapsed).toBe("true");
  expect(tab("デザイン").getAttribute("aria-selected")).toBe("true");
});

it("moves the details into the comparison while the editor is narrow, and back when it widens", async () => {
  // The comparison follows the editor's width through a ResizeObserver, which happy-dom never calls back.
  const resized: (() => void)[] = [];
  vi.spyOn(document.defaultView!, "ResizeObserver").mockImplementation(
    class {
      constructor(callback: ResizeObserverCallback) {
        resized.push(() => callback([], this as unknown as ResizeObserver));
      }
      observe() {}
      unobserve() {}
      disconnect() {}
    } as unknown as typeof ResizeObserver,
  );
  setup();
  const rect = vi.spyOn(root, "getBoundingClientRect").mockReturnValue(sized(480));
  await look([notes("s1", "一つ目")], { title: "ノートを書く", request: "書いて" });
  const head = root.querySelector<HTMLElement>(".pg-compare-head")!;
  const shown = () => [...details().querySelectorAll<HTMLElement>("button:not([hidden])")].map((button) => button.textContent);
  expect(pane().hasAttribute("data-narrow")).toBe(true);
  expect(details().parentElement!.className).toBe("pg-compare-bottom");
  expect([shown(), root.dataset.inspectorCollapsed]).toEqual([["すべて元に戻す", "閉じる"], "true"]);
  // What the change is for sits above the cards.
  expect(head.textContent).toContain("ノートを書く");
  expect(head.nextElementSibling).toBe(cardOf("slide:s1"));
  rect.mockReturnValue(sized(1200));
  for (const callback of resized) callback();
  expect(pane().hasAttribute("data-narrow")).toBe(false);
  expect([details().parentElement, head.textContent, root.dataset.inspectorCollapsed]).toEqual([app.ui.aside, "", "false"]);
  expect(details().textContent).toContain("「書いて」");
  expect(shown()).toEqual(["すべて元に戻す", "閉じる"]);
});

it("outlines what the change added, changed and restacked in one way, until the switch or the H key turns that off", async () => {
  setup((deck) => deck.slides[0]!.elements.push(textBox("s1-box", "箱", 700000)));
  await look([
    { type: "reorderElements", elementIds: ["s1-text"], order: "front" },
    { type: "addShape", slideId: "s2", id: "added", geometry: "rect", rect: { x: 10, y: 10, width: 50, height: 20 } },
  ]);
  expect(cards().map(({ outlined }) => outlined)).toEqual([["s1-text"], ["added"]]);
  expect(allRows()).toEqual(["テキストの重なり順最背面→最前面", "図形の追加—"]);
  const toggle = root.querySelector<HTMLButtonElement>(".pg-compare-switch")!;
  expect([pane().dataset.outlines, toggle.getAttribute("aria-checked")]).toEqual(["shown", "true"]);
  toggle.click();
  expect([pane().dataset.outlines, toggle.getAttribute("aria-checked")]).toEqual(["hidden", "false"]);
  press("h");
  expect(pane().dataset.outlines).toBe("shown");
});

it("lists each value that changed, with its value before and now", async () => {
  setup();
  await look([
    { type: "setTextStyle", target: { elementId: "s1-text" }, style: { color: "FF0000", bold: true, fontSize: 60 } },
    { type: "setSlideProps", slideId: "s2", props: { hidden: true } },
    write("s2-text", "直した"),
    { type: "setElementProps", elementId: "s2-text", props: { frame: createFrame(500000, 500000, 3000000, 600000) } },
  ]);
  expect(allRows()).toEqual([
    "テキストの文字サイズ18pt→60pt",
    "テキストの文字色濃色 1→#FF0000",
    "テキストの太字なし→あり",
    "スライドの表示表示→非表示",
    "テキストの文字二枚目→直した",
    "テキスト書式や位置",
  ]);
  expect([...root.querySelectorAll(".pg-compare-disclosure")].map((node) => node.textContent)).toEqual(["▸変更 3件", "▸変更 3件"]);
});

it("folds each card's rows under its count until the person opens them, and keeps them so through a further write", async () => {
  setup();
  const id = await look([notes("s1", "一つ目"), notes("s2", "二つ目")]);
  const disclosure = (part: string) => cardOf(part).querySelector<HTMLButtonElement>("button[aria-expanded]")!;
  expect(rowsOf(root)).toEqual([]);
  expect(disclosure("slide:s1").getAttribute("aria-controls")).toBe(cardOf("slide:s1").querySelector(".pg-compare-rows")!.id);
  disclosure("slide:s1").click();
  expect(rowsOf(root)).toEqual(["ノート（なし）→一つ目"]);
  await app.write([notes("s1", "書き直した")], { changeId: id });
  expect([disclosure("slide:s1"), disclosure("slide:s2")].map((node) => node.getAttribute("aria-expanded"))).toEqual(["true", "false"]);
  expect(rowsOf(root)).toEqual(["ノート（なし）→書き直した"]);
  disclosure("slide:s1").click();
  expect(rowsOf(root)).toEqual([]);
});

it("fits the slides to their cards again when opening the rows brings in the scroll bar of the list", async () => {
  setup();
  let width = 1016;
  vi.spyOn(HTMLElement.prototype, "clientWidth", "get").mockImplementation(() => width);
  await look([notes("s1", "一つ目")]);
  const slide = () => root.querySelector<HTMLElement>(".pg-compare-slide")!.style.width;
  const before = Number.parseFloat(slide());
  width -= 16;
  cardOf("slide:s1").querySelector<HTMLButtonElement>("button[aria-expanded]")!.click();
  expect(Number.parseFloat(slide())).toBe(before - 8);
});

it("shows one slide from the breadcrumb bar with its rows, and Esc goes back to the cards and then to the editor", async () => {
  setup();
  await look([notes("s1", "一つ目"), notes("s2", "二つ目")], { title: "ノートを書く" });
  const opener = root.querySelectorAll<HTMLButtonElement>(".pg-compare-open")[1]!;
  expect(opener.getAttribute("aria-label")).toBe("スライド1の今を1枚で表示");
  opener.click();
  const bar = () => root.querySelector(".pg-compare-bar")!.textContent;
  const one = () => root.querySelector<HTMLElement>(".pg-compare-one")!;
  expect([pane().dataset.mode, bar()]).toEqual(["one", "AI の変更‹ ノートを書く›スライド11 / 2‹›変更前今変更箇所を囲む"]);
  expect(rowsOf(one())).toEqual(["ノート（なし）→一つ目"]);
  press("ArrowRight");
  expect(rowsOf(one())).toEqual(["ノート（なし）→二つ目"]);
  press(" ");
  expect(root.querySelector('.pg-compare-sides button[aria-pressed="true"]')?.textContent).toBe("変更前");
  expect(rowsOf(one())).toEqual(["ノート（なし）→二つ目"]);
  press("Escape");
  expect([pane().dataset.mode, bar()]).toEqual([undefined, "AI の変更ノートを書く変更箇所を囲む"]);
  expect(rowsOf(root)).toEqual([]);
  expect(document.activeElement?.closest(".pg-compare-card")).toBe(cardOf("slide:s2"));
  press("Escape");
  expect(root.dataset.comparing).toBeUndefined();
});

it("selects the slide that it shows in the slide list, without moving the canvas", async () => {
  setup();
  const id = await look([notes("s1", "一つ目"), notes("s2", "二つ目")]);
  const pressed = () => root.querySelector<HTMLElement>('.pg-thumb[aria-pressed="true"]')?.dataset.slideId;
  expect(pressed()).toBe("s1");
  root.querySelector<HTMLButtonElement>(".pg-compare-open")!.click();
  press("ArrowRight");
  expect(pressed()).toBe("s2");
  // The person has now looked at the slide, so its dot is gone.
  expect(root.querySelector(".pg-thumb[data-unseen]")).toBeNull();
  // A further write keeps the slide on screen.
  await app.write([notes("s1", "書き直した")], { changeId: id });
  expect(root.querySelector(".pg-compare-bar h3")?.textContent).toBe("スライド2");
  expect(pressed()).toBe("s2");
  // A press in the list goes to the card of the slide.
  root.querySelector<HTMLButtonElement>('.pg-thumb[data-slide-id="s1"]')!.click();
  expect([pane().dataset.mode, pressed(), canvas().state.slideId]).toEqual([undefined, "s1", "s1"]);
});

it("keeps the focus where the person is while the cards are drawn again, and gives it to the canvas when it closes", async () => {
  setup();
  const id = await look([notes("s1", "一つ目"), notes("s2", "二つ目")]);
  root.querySelectorAll<HTMLButtonElement>(".pg-compare-open")[3]!.focus();
  await app.write([notes("s1", "書き直した")], { changeId: id });
  expect(document.activeElement).toBe(root.querySelectorAll(".pg-compare-open")[3]);
  press("h", document.activeElement!);
  expect(pane().dataset.outlines).toBe("hidden");
  buttonIn(details(), "すべて元に戻す").focus();
  await app.write([notes("s2", "これも")], { changeId: id });
  expect(document.activeElement).toBe(buttonIn(details(), "すべて元に戻す"));
  press("Escape", document.activeElement!);
  expect(document.activeElement).toBe(root.querySelector(".pg-canvas"));
  // A comparison closed while the person types elsewhere leaves the focus there.
  const prompt = document.body.appendChild(document.createElement("textarea"));
  await look([notes("s1", "また")]);
  prompt.focus();
  buttonIn(details(), "閉じる").click();
  expect(document.activeElement).toBe(prompt);
});

it("opens each change at the top of its cards", async () => {
  setup();
  await look([notes("s1", "一つ目"), notes("s2", "二つ目")]);
  const list = root.querySelector<HTMLElement>(".pg-compare-list")!;
  list.scrollTop = 300;
  await look([notes("s2", "別の二つ目")], { title: "二つ目" });
  expect(list.scrollTop).toBe(0);
});

it("folds a long request and explanation to three lines until the person reads on", async () => {
  setup();
  const proto = Object.getPrototypeOf(document.createElement("span")) as HTMLElement;
  vi.spyOn(proto, "scrollHeight", "get").mockReturnValue(120);
  vi.spyOn(proto, "clientHeight", "get").mockReturnValue(54);
  await look([notes("s1", "一つ目")], { request: "長い依頼".repeat(40), summary: "長い説明".repeat(40) });
  const more = () =>
    [...details().querySelectorAll<HTMLButtonElement>("button:not([hidden])")].filter((b) => b.textContent === "続きを読む");
  await vi.waitFor(() => expect(more()).toHaveLength(2));
  more()[0]!.click();
  expect(root.querySelector(".pg-compare-clamp")!.hasAttribute("data-expanded")).toBe(true);
  expect(more()).toHaveLength(1);
});

it("measures the texts again when the one-slide view that covered them closes", async () => {
  setup();
  vi.spyOn(root, "getBoundingClientRect").mockReturnValue(sized(480));
  // The cards, with the texts above them, have no size while one slide takes their place.
  const height = (whole: number) => () => (pane().dataset.mode === "one" ? 0 : whole);
  const proto = Object.getPrototypeOf(document.createElement("span")) as HTMLElement;
  vi.spyOn(proto, "scrollHeight", "get").mockImplementation(height(120));
  vi.spyOn(proto, "clientHeight", "get").mockImplementation(height(54));
  const id = await look([notes("s1", "一つ目")], { summary: "長い説明".repeat(40) });
  const more = () =>
    [...root.querySelectorAll<HTMLButtonElement>(".pg-compare-head button:not([hidden])")].map((button) => button.textContent);
  await vi.waitFor(() => expect(more()).toEqual(["続きを読む"]));
  root.querySelector<HTMLButtonElement>(".pg-compare-open")!.click();
  await app.write([notes("s1", "続き")], { changeId: id, summary: "もっと長い説明".repeat(40) });
  await new Promise((resolve) => requestAnimationFrame(resolve));
  expect(more()).toEqual([]);
  press("Escape");
  expect(more()).toEqual(["続きを読む"]);
});

it("keeps the card that the person asked for current when the list cannot scroll it to the top", async () => {
  setup();
  await look([notes("s1", "一つ目"), notes("s2", "二つ目")]);
  const list = root.querySelector<HTMLElement>(".pg-compare-list")!;
  const pressed = () => root.querySelector<HTMLElement>('.pg-thumb[aria-pressed="true"]')?.dataset.slideId;
  // Both cards fit in the list, so showing the second one scrolls it only a little and the first stays on top.
  vi.spyOn(list, "getBoundingClientRect").mockReturnValue({ top: 0, bottom: 800 } as DOMRect);
  vi.spyOn(cardOf("slide:s1"), "getBoundingClientRect").mockReturnValue({ top: 0, bottom: 400 } as DOMRect);
  const second = vi.spyOn(cardOf("slide:s2"), "getBoundingClientRect").mockReturnValue({ top: 400, bottom: 790 } as DOMRect);
  root.querySelector<HTMLButtonElement>('.pg-thumb[data-slide-id="s2"]')!.click();
  list.dispatchEvent(new Event("scroll"));
  expect(pressed()).toBe("s2");
  // Once the person scrolls it out of view, the list follows the scroll again.
  second.mockReturnValue({ top: 900, bottom: 1290 } as DOMRect);
  list.dispatchEvent(new Event("scroll"));
  expect(pressed()).toBe("s1");
});

it("keeps its keys after a press on 続きを読む, すべて元に戻す or an empty area", async () => {
  setup();
  const proto = Object.getPrototypeOf(document.createElement("span")) as HTMLElement;
  vi.spyOn(proto, "scrollHeight", "get").mockReturnValue(120);
  vi.spyOn(proto, "clientHeight", "get").mockReturnValue(54);
  await look([notes("s1", "一つ目")], { request: "長い依頼".repeat(40) });
  await vi.waitFor(() => expect(buttonIn(details(), "続きを読む")).toBeTruthy());
  // A browser moves the focus to the body when the control that has it hides, so the comparison must have moved it before.
  for (const label of ["続きを読む", "すべて元に戻す"]) {
    const button = buttonIn(details(), label);
    button.focus();
    button.click();
    await app.settle();
    expect(button.hidden, label).toBe(true);
    expect(document.activeElement, label).toBe(details());
  }
  // A press on an area without a control gives the focus to the nearest of these that holds it.
  expect([pane().getAttribute("tabindex"), details().getAttribute("tabindex")]).toEqual(["-1", "-1"]);
  press("h", document.activeElement!);
  expect(pane().dataset.outlines).toBe("hidden");
  press("Escape", document.activeElement!);
  expect(pane().hidden).toBe(true);
});

it("gives the editor back when the host connects the changes again while it shows", async () => {
  setup();
  await look([notes("s1", "一つ目")]);
  app.ui.followChanges({ subscribe: () => () => {}, list: () => [], compare: () => undefined, takeBack: () => {} });
  expect(root.dataset.comparing).toBeUndefined();
  expect(app.ui.aside.hasAttribute("data-comparing")).toBe(false);
  expect([tab("デザイン").disabled, buttonIn(root, "マスター編集").disabled]).toEqual([false, false]);
  expect(root.querySelector<HTMLElement>(".pg-slide-actions")!.inert).toBe(false);
  expect(canvas().canExecute("edit")).toBe(true);
  expect(root.querySelectorAll(".pg-compare-pane, .pg-compare-details")).toHaveLength(1);
});

it("lays the cards out again and counts them as seen when the one-slide view closes", async () => {
  setup();
  let width = 1000;
  vi.spyOn(HTMLElement.prototype, "clientWidth", "get").mockImplementation(function (this: HTMLElement) {
    // The cards have no size while one slide takes their place.
    return this.closest(".pg-compare-list") && pane().dataset.mode === "one" ? 0 : width;
  });
  const id = await look([notes("s1", "一つ目"), notes("s2", "二つ目")]);
  const slide = () => Number.parseFloat(root.querySelector<HTMLElement>(".pg-compare-slide")!.style.width);
  const list = root.querySelector<HTMLElement>(".pg-compare-list")!;
  const rect = { top: 0, bottom: 800 } as DOMRect;
  vi.spyOn(HTMLElement.prototype, "getBoundingClientRect").mockImplementation(function (this: HTMLElement) {
    return this === list || this.matches(".pg-compare-card") ? rect : ({ ...rect, width: 1200 } as DOMRect);
  });
  const before = slide();
  root.querySelector<HTMLButtonElement>(".pg-compare-open")!.click();
  await app.write([notes("s2", "書き足した")], { changeId: id });
  expect(root.querySelector('.pg-thumb[data-slide-id="s2"]')!.hasAttribute("data-unseen")).toBe(true);
  width = 800;
  press("Escape");
  expect(before - slide()).toBe(100);
  expect(root.querySelector(".pg-thumb[data-unseen]")).toBeNull();
});

it("leaves the focus in the slide list when the person presses a slide there while one slide shows", async () => {
  setup();
  await look([notes("s1", "一つ目"), notes("s2", "二つ目")]);
  root.querySelector<HTMLButtonElement>(".pg-compare-open")!.click();
  const focused: (Element | null)[] = [];
  root.addEventListener("focusin", () => focused.push(document.activeElement));
  const thumb = root.querySelector<HTMLButtonElement>('.pg-thumb[data-slide-id="s2"]')!;
  thumb.focus();
  thumb.click();
  expect(pane().dataset.mode).toBeUndefined();
  expect(focused).toEqual([thumb]);
});

it("names only the values that changed when a text comes back with its properties in another order", async () => {
  setup();
  const element = canvas().editor.deck.slides[0]!.elements[0]!;
  if (element.type !== "shape") throw new Error();
  const reversed = (value: unknown): unknown =>
    value && typeof value === "object" && !Array.isArray(value)
      ? Object.fromEntries(
          Object.entries(value)
            .reverse()
            .map(([key, item]) => [key, reversed(item)]),
        )
      : Array.isArray(value)
        ? value.map(reversed)
        : value;
  const text = structuredClone(element.text!);
  const [run] = text.paragraphs[0]!.inlines;
  if (run?.type !== "text") throw new Error();
  run.style.bold = !run.style.bold;
  await look([{ type: "setElementProps", elementId: "s1-text", props: { text: reversed(text) } }]);
  expect(allRows()).toEqual(["テキストの太字なし→あり"]);
});

it("shows the first slide of a section that the person presses in the list, and leaves the canvas where it was", async () => {
  setup((deck) => {
    deck.sections = [
      { id: "one", name: "前", slideIds: ["s1"] },
      { id: "two", name: "後", slideIds: ["s2"] },
    ];
  });
  await look([notes("s1", "一つ目"), notes("s2", "二つ目")]);
  const { slideId, slides } = canvas().state;
  buttonIn(root, "セクション: 後").click();
  expect(canvas().state).toMatchObject({ slideId, slides });
  expect(root.querySelector<HTMLElement>('.pg-thumb[aria-current="true"]')!.dataset.slideId).toBe("s2");
});
