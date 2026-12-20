import { applyOperation, moveSlides, slideDropOrder } from "@ptica/core/engine";
// @vitest-environment happy-dom

import { addSlide, createDeck, createEmptyDeck, createSlide, Editor, setPlainText } from "@ptica/extension-office/model";
import { createProposalSession, type ProposalSession } from "@ptica/llm-tools";
import { afterEach, expect, it, vi } from "vitest";
import { StandardEditor } from "./standard-editor.ts";

let ui: StandardEditor;
afterEach(() => {
  ui?.dispose();
  document.body.replaceChildren();
});
let proposals: ProposalSession;
function setup() {
  const deck = createEmptyDeck();
  deck.slides = Array.from({ length: 6 }, (_, i) => ({ ...createSlide(`s${i}`), notes: `本文${i}` }));
  const root = document.createElement("div");
  document.body.append(root);
  proposals = createProposalSession();
  ui = new StandardEditor(root, { deck, createEditor: proposals.createEditor });
  proposals.attach(ui.canvas);
  return deck;
}
const thumb = (id: string) => document.querySelector<HTMLButtonElement>(`.pg-thumb[data-slide-id="${id}"]`)!;
const click = (id: string, init: MouseEventInit = {}) => thumb(id).dispatchEvent(new MouseEvent("click", { bubbles: true, ...init }));
const selected = () => [...document.querySelectorAll<HTMLElement>('.pg-thumb[aria-pressed="true"]')].map((b) => b.dataset.slideId!);
const key = (id: string, value: string, init: KeyboardEventInit = {}) =>
  thumb(id).dispatchEvent(new KeyboardEvent("keydown", { bubbles: true, cancelable: true, key: value, ...init }));
const menu = (label: string) =>
  [...document.querySelectorAll<HTMLButtonElement>('[role="menuitem"]')].find((b) => b.textContent === label)!;

it("サムネイルのEnterで直後に1枚追加し、新しいサムネイルから続けて追加できる", () => {
  const before = setup();
  click("s1");
  thumb("s1").focus();
  const host = vi.fn();
  window.addEventListener("keydown", host);
  try {
    expect(key("s1", "Enter")).toBe(false);
    const added = ui.canvas.editor.deck.slides[2]!;
    expect(ui.canvas.editor.deck.slides.map((s) => s.id)).toEqual(["s0", "s1", added.id, "s2", "s3", "s4", "s5"]);
    expect(added.notes).toBe("");
    expect(selected()).toEqual([added.id]);
    expect(ui.canvas.state.slideIndex).toBe(2);
    expect(document.activeElement).toBe(thumb(added.id));
    expect(host).not.toHaveBeenCalled();
    const once = ui.canvas.editor.deck;
    key(added.id, "Enter");
    const next = ui.canvas.editor.deck.slides[3]!;
    expect(ui.canvas.editor.deck.slides).toHaveLength(8);
    expect(selected()).toEqual([next.id]);
    expect(document.activeElement).toBe(thumb(next.id));
    ui.canvas.undo();
    expect(ui.canvas.editor.deck).toEqual(once);
    ui.canvas.undo();
    expect(ui.canvas.editor.deck).toEqual(before);
    ui.canvas.redo();
    expect(ui.canvas.editor.deck).toEqual(once);
  } finally {
    window.removeEventListener("keydown", host);
  }
});

it("複数選択のEnterは選択の末尾に1枚だけ追加し、既定より選択元のレイアウトを優先する", () => {
  setup();
  const editor = new Editor(createDeck());
  const layout = editor.deck.masterLayouts!.find((l) => l.id !== editor.deck.defaultMasterLayoutId)!;
  editor.transact({ operations: addSlide(editor.deck, "first") });
  editor.transact({ operations: addSlide(editor.deck, "last", 1, layout.id) });
  const source = editor.deck.slides[1]!;
  editor.transact({ operations: setPlainText(editor.deck, { elementId: source.elements[0]!.id }, "複製しない本文") });
  ui.replaceDocument(editor.deck, {});
  click("last");
  click("first", { ctrlKey: true });
  key("first", "Enter");
  const added = ui.canvas.editor.deck.slides[2]!;
  expect(ui.canvas.editor.deck.slides).toHaveLength(3);
  expect(added.masterLayoutId).toBe(layout.id);
  expect(added.elements).toHaveLength(source.elements.length);
  expect(JSON.stringify(added)).not.toContain("複製しない本文");
  expect(added.elements.every((e) => source.elements.every((old) => old.id !== e.id))).toBe(true);
  expect(selected()).toEqual([added.id]);
  expect(document.activeElement).toBe(thumb(added.id));
  ui.canvas.undo();
  expect(ui.canvas.editor.deck).toEqual(editor.deck);
});

it("修飾キー付きEnter・IME変換中・選択なし・提案プレビュー中はスライドを追加しない", () => {
  const before = setup();
  for (const init of [{ ctrlKey: true }, { metaKey: true }, { altKey: true }, { shiftKey: true }, { isComposing: true }, { keyCode: 229 }])
    key("s0", "Enter", init);
  expect(ui.canvas.editor.version).toBe(0);
  click("s0", { ctrlKey: true });
  key("s0", "Enter");
  expect(ui.canvas.editor.version).toBe(0);
  click("s0");
  proposals.tools.execute("read_deck", {});
  const proposal = proposals.tools.execute("propose_edits", {
    baseVersion: ui.canvas.editor.version,
    label: "プレビュー",
    edits: [{ type: "addSlide", id: "preview" }],
  });
  expect(proposal.isError).toBe(false);
  expect(ui.canvas.previewId).not.toBeNull();
  key("s0", "Enter");
  expect(ui.canvas.editor.deck).toEqual(before);
  expect(ui.canvas.editor.version).toBe(0);
});

it("追加・複製・削除は表示と選択を確定して一度だけ通知し、Undoで元に戻せる", () => {
  setup();
  click("s1");
  const shown: string[][] = [];
  ui.canvas.subscribe(() => shown.push([ui.canvas.editor.deck.slides[ui.canvas.state.slideIndex]?.id ?? "", ...selected()]));
  for (const label of ["スライドを追加", "スライドを複製", "スライドを削除"]) {
    const before = ui.canvas.editor.deck;
    const id = before.slides[ui.canvas.state.slideIndex]!.id;
    thumb(id).dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true }));
    shown.length = 0;
    menu(label).click();
    expect(shown).toHaveLength(1);
    const active = ui.canvas.editor.deck.slides[ui.canvas.state.slideIndex]!.id;
    expect(shown[0]).toEqual([active, active]);
    if (label !== "スライドを削除") expect(active).not.toBe(id);
    ui.canvas.undo();
    expect(ui.canvas.editor.deck).toEqual(before);
  }
});

it("他のページの追加・削除・Undoで表示中のページを切り替えない", () => {
  setup();
  click("s3");
  ui.canvas.editor.transact({ operations: [{ type: "insertSlide", index: 0, slide: createSlide("new") }] });
  expect(ui.canvas.editor.deck.slides[ui.canvas.state.slideIndex]!.id).toBe("s3");
  ui.canvas.editor.transact({ operations: [{ type: "deleteSlide", slideId: "s1" }] });
  expect(ui.canvas.editor.deck.slides[ui.canvas.state.slideIndex]!.id).toBe("s3");
  ui.canvas.undo();
  ui.canvas.undo();
  expect(ui.canvas.editor.deck.slides[ui.canvas.state.slideIndex]!.id).toBe("s3");
  expect(selected()).toEqual(["s3"]);
});

it("Ctrl/⌘で追加・解除し、通常クリックは表示中のスライドでも単一選択に戻す", () => {
  setup();
  click("s1");
  click("s3", { ctrlKey: true });
  click("s5", { metaKey: true });
  expect(selected()).toEqual(["s1", "s3", "s5"]);
  expect(ui.canvas.editor.deck.slides[ui.canvas.state.slideIndex]!.id).toBe("s5");
  click("s3", { ctrlKey: true });
  expect(selected()).toEqual(["s1", "s5"]);
  click("s5");
  expect(selected()).toEqual(["s5"]);
  click("s5", { ctrlKey: true });
  expect(selected()).toEqual([]);
  key("s5", "Delete");
  expect(ui.canvas.editor.deck.slides).toHaveLength(6);
  expect(ui.canvas.editor.version).toBe(0);
});
it("Shiftの基点を保持して範囲を広げ縮め、Ctrl+Shiftは既存選択へ範囲を加える", () => {
  setup();
  click("s3");
  click("s5", { shiftKey: true });
  expect(selected()).toEqual(["s3", "s4", "s5"]);
  click("s4", { shiftKey: true });
  expect(selected()).toEqual(["s3", "s4"]);
  click("s1", { shiftKey: true });
  expect(selected()).toEqual(["s1", "s2", "s3"]);
  click("s5", { ctrlKey: true });
  click("s4", { ctrlKey: true, shiftKey: true });
  expect(selected()).toEqual(["s1", "s2", "s3", "s4", "s5"]);
  key("s4", "ArrowUp", { shiftKey: true });
  expect(selected()).toEqual(["s3", "s4", "s5"]);
  expect(ui.canvas.editor.version).toBe(0);
});
it("選択済みの右クリックは維持し、複数ページを元の順番で複製して一度のUndoで戻す", () => {
  const before = setup();
  click("s1");
  click("s3", { ctrlKey: true });
  thumb("s1").dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true }));
  expect(selected()).toEqual(["s1", "s3"]);
  menu("スライドを複製").click();
  expect(ui.canvas.editor.deck.slides.slice(4, 6).map((s) => s.notes)).toEqual(["本文1", "本文3"]);
  expect(selected()).toEqual(ui.canvas.editor.deck.slides.slice(4, 6).map((s) => s.id));
  ui.canvas.undo();
  expect(ui.canvas.editor.deck).toEqual(before);
  click("s1");
  click("s3", { ctrlKey: true });
  thumb("s5").dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true }));
  expect(selected()).toEqual(["s5"]);
});
it("選択全体を削除し、全選択からの全削除もUndoできる", () => {
  const before = setup();
  click("s1");
  click("s3", { ctrlKey: true });
  key("s3", "Delete");
  expect(ui.canvas.editor.deck.slides.map((s) => s.id)).toEqual(["s0", "s2", "s4", "s5"]);
  ui.canvas.undo();
  expect(ui.canvas.editor.deck).toEqual(before);
  key("s0", "a", { ctrlKey: true });
  expect(selected()).toHaveLength(6);
  key("s0", "Delete");
  expect(ui.canvas.editor.deck.slides).toEqual([]);
  ui.canvas.undo();
  expect(ui.canvas.editor.deck).toEqual(before);
});
it("外部更新で選択IDと基点を保ち、別文書を開いたら選択を初期化する", () => {
  const deck = setup();
  click("s1");
  click("s4", { ctrlKey: true });
  ui.replaceDocument({ ...deck, slides: deck.slides.toReversed() }, {}, { preserveView: true });
  expect(selected()).toEqual(["s4", "s1"]);
  click("s2", { shiftKey: true });
  expect(selected()).toEqual(["s4", "s3", "s2"]);
  ui.replaceDocument(deck, {});
  expect(selected()).toEqual(["s0"]);
});
it("複数ページの前後移動は順序を保ち、同じ位置への移動は履歴を増やさない", () => {
  const before = setup(),
    order = before.slides.map((s) => s.id);
  expect(slideDropOrder(order, ["s1", "s3"], 6)).toEqual(["s0", "s2", "s4", "s5", "s1", "s3"]);
  expect(slideDropOrder(order, ["s1", "s3"], 0)).toEqual(["s1", "s3", "s0", "s2", "s4", "s5"]);
  expect(moveSlides(before, ["s1", "s2"], 2)).toEqual([]);
  const result = ui.canvas.editor.transact({ operations: moveSlides(before, ["s1", "s3"], 6) });
  expect(result.ok).toBe(true);
  ui.canvas.undo();
  expect(ui.canvas.editor.deck).toEqual(before);
});

it("すべての選択・挿入位置で選択したページだけを移動する", () => {
  const deck = setup(),
    order = deck.slides.map((s) => s.id);
  for (let mask = 0; mask < 2 ** order.length; mask++) {
    const ids = order.filter((_, i) => mask & (1 << i));
    for (let slot = 0; slot <= order.length; slot++) {
      const operations = moveSlides(deck, ids, slot);
      expect(operations.length).toBeLessThanOrEqual(ids.length);
      expect(operations.every((op) => op.type === "moveSlide" && ids.includes(op.slideId))).toBe(true);
      const moved = operations.reduce((current, op) => applyOperation(current, op).deck, deck);
      expect(moved.slides.map((s) => s.id)).toEqual(slideDropOrder(order, ids, slot));
    }
  }
});

it("並べ替えとUndo/Redoで表示ページ・複数選択・書式欄を保持する", () => {
  setup();
  click("s1");
  click("s3", { ctrlKey: true });
  thumb("s3").dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true }));
  const properties = [...document.querySelector(".pg-properties")!.children];
  menu("スライドを末尾へ").click();
  for (const action of [() => {}, () => ui.canvas.undo(), () => ui.canvas.redo()]) {
    action();
    expect(ui.canvas.editor.deck.slides[ui.canvas.state.slideIndex]!.id).toBe("s3");
    expect(selected()).toEqual(["s1", "s3"]);
    expect([...document.querySelector(".pg-properties")!.children]).toEqual(properties);
  }
});

it("浮かぶマーカーで表示スライドを切り替え、追加とUndoにも追従する", () => {
  const before = setup();
  const marker = (id: string) => document.querySelector<HTMLButtonElement>(`.pg-slide-marker[data-slide-id="${id}"]`)!;
  marker("s3").click();
  expect(ui.canvas.state.slideIndex).toBe(3);
  expect(selected()).toEqual(["s3"]);
  expect(marker("s3").getAttribute("aria-current")).toBe("true");
  expect(ui.canvas.editor.deck).toEqual(before);
  expect(ui.canvas.editor.version).toBe(0);
  key("s3", "Enter");
  const added = ui.canvas.editor.deck.slides[4]!;
  expect(marker(added.id).getAttribute("aria-current")).toBe("true");
  expect(document.querySelectorAll(".pg-slide-marker")).toHaveLength(7);
  ui.canvas.undo();
  expect(document.querySelectorAll(".pg-slide-marker")).toHaveLength(6);
  expect(marker(added.id)).toBeNull();
  expect(ui.canvas.editor.deck).toEqual(before);
});

it("opening another document pins the list again, and a host update keeps the list as the user left it", () => {
  const deck = setup();
  const root = document.querySelector<HTMLElement>(".pg-slide-panel")!.parentElement!;
  const pin = root.querySelector<HTMLButtonElement>(".pg-slide-pin")!;
  expect(root.dataset.slidesCollapsed).toBe("false");
  pin.click();
  expect(root.dataset.slidesCollapsed).toBe("true");
  ui.replaceDocument(deck, {}, { preserveView: true });
  expect(root.dataset.slidesCollapsed).toBe("true");
  ui.replaceDocument(deck, {});
  expect(root.dataset.slidesCollapsed).toBe("false");
  expect(root.dataset.slidesPeek).toBeUndefined();
});

it("reads the canvas state a fixed number of times to show another slide, however many slides there are", () => {
  const reads = (count: number) => {
    const deck = createEmptyDeck();
    for (let i = 0; i < count; i++) deck.slides.push(createSlide(`s${i}`));
    const root = document.createElement("div");
    document.body.append(root);
    const editor = new StandardEditor(root, { deck });
    const state = vi.spyOn(editor.canvas, "state", "get");
    editor.canvas.selectSlide(1);
    const n = state.mock.calls.length;
    editor.dispose();
    root.remove();
    return n;
  };
  expect(reads(200)).toBe(reads(20));
});
