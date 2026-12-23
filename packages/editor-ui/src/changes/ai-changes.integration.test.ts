// @vitest-environment happy-dom
// What the editor shows of the changes that agents make: the list in the AI tab, the dots of the slides and the notice.

import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
} from "@ptica/extension-office/model";
import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { type EditedByAi, editedByAi } from "../../../../tests/fixtures/edited-by-ai.ts";

let root: HTMLElement;
let app: EditedByAi;
beforeEach(() => {
  const deck = createEmptyDeck();
  deck.slides = ["s1", "s2", "s3"].map((id) =>
    createSlide(id, [
      createTextBox(`${id}-text`, createFrame(0, 0, 3000000, 600000), createTextBody([createParagraph([createTextRun(id)])])),
    ]),
  );
  root = document.body.appendChild(document.createElement("div"));
  app = editedByAi(root, deck);
});
afterEach(() => {
  vi.restoreAllMocks();
  app.ui.dispose();
  document.body.replaceChildren();
});

const WARNING = "あとの編集も消えることがあります";
/** The person writes the notes of a slide. */
const type = async (slideId: string, text: string) => {
  app.ui.canvas.execute([{ type: "setSlideProps", slideId, props: { notes: text } }] as never);
  await app.settle();
};
const description = (button: HTMLElement) =>
  button
    .getAttribute("aria-describedby")!
    .split(" ")
    .map((id) => document.getElementById(id)!.textContent);
const notes = (slideId: string, text: string) => ({ type: "setSpeakerNotes", slideId, text });
const notesOf = (index: number) => app.ui.canvas.editor.deck.slides[index]!.notes;
const cards = () =>
  [...root.querySelectorAll<HTMLElement>(".pg-change-card")].map((card) => ({
    title: card.querySelector(".pg-change-title")!.textContent,
    request: card.querySelector<HTMLElement>(".pg-change-request:not([hidden])")?.textContent,
    said: [...card.querySelectorAll<HTMLElement>(".pg-pill:not([hidden])")].map((mark) => mark.textContent),
    buttons: [...card.querySelectorAll<HTMLElement>(".pg-change-actions:not([hidden]) button")].map((button) => button.textContent),
  }));
const cardButton = (title: string, label: string) =>
  [...root.querySelectorAll<HTMLElement>(".pg-change-card")]
    .find((card) => card.querySelector(".pg-change-title")!.textContent === title)!
    .querySelectorAll("button")[label === "確認する" ? 0 : 1]!;
const dots = (selector: string) => [...root.querySelectorAll<HTMLElement>(`${selector}[data-unseen]`)].map((node) => node.dataset.slideId);
const toast = () => root.querySelector<HTMLElement>(".pg-notice");
const toastButton = (label: string) => [...toast()!.querySelectorAll("button")].find((button) => button.textContent === label)!;
const BOTH = ["確認する", "元に戻す"];

it("lists the changes in the AI tab, the one written last first, each with its request and its two buttons", async () => {
  const list = root.querySelector<HTMLElement>(".pg-changes")!;
  expect(root.querySelector(`#${CSS.escape(list.getAttribute("aria-labelledby")!)}`)!.textContent).toBe("AI の変更");
  expect([list.querySelector<HTMLElement>(".pg-changes-empty:not([hidden])")?.textContent, cards()]).toEqual(["まだありません。", []]);
  const first = await app.write([notes("s1", "一")], { title: "一つ目", request: "一つ目を頼む" });
  await app.write([notes("s2", "二")], { title: "二つ目" });
  expect(list.querySelector(".pg-changes-empty:not([hidden])")).toBeNull();
  expect(cards()).toEqual([
    { title: "二つ目", request: undefined, said: [], buttons: BOTH },
    { title: "一つ目", request: "「一つ目を頼む」", said: [], buttons: BOTH },
  ]);
  // The buttons of every card say the same, so a screen reader reads the title of the change with them.
  expect(document.getElementById(cardButton("一つ目", "元に戻す").getAttribute("aria-describedby")!)?.textContent).toBe("一つ目");
  await app.write([notes("s1", "一の続き")], { title: "一つ目", request: "一つ目を頼む", changeId: first });
  expect(cards().map(({ title }) => title)).toEqual(["一つ目", "二つ目"]);
});

it("takes a change back from its card, and follows the undo and the redo of that", async () => {
  await app.write([notes("s1", "一"), notes("s2", "二")], { title: "ノートを書く" });
  const button = cardButton("ノートを書く", "元に戻す");
  button.focus();
  button.click();
  await app.settle();
  expect([notesOf(0), notesOf(1)]).toEqual(["", ""]);
  expect(cards()).toMatchObject([{ said: ["元に戻した"], buttons: [] }]);
  // The button is gone, and the card that says so has the focus.
  expect(document.activeElement).toBe(root.querySelector(".pg-change-card"));
  app.ui.canvas.undo();
  await app.settle();
  expect(notesOf(0)).toBe("一");
  expect(cards()).toMatchObject([{ said: [], buttons: BOTH }]);
  app.ui.canvas.undo();
  await app.settle();
  expect(cards()).toMatchObject([{ said: ["元に戻した"], buttons: [] }]);
});

it("leaves the slide on screen as it is and marks the other slides that a write changed until the person looks at them", async () => {
  app.ui.canvas.selectSlide(1);
  await app.write([notes("s1", "一"), notes("s2", "二"), notes("s3", "三")]);
  expect(app.ui.canvas.state.slideId).toBe("s2");
  expect([dots(".pg-thumb"), dots(".pg-slide-marker")]).toEqual([
    ["s1", "s3"],
    ["s1", "s3"],
  ]);
  expect(root.querySelector('.pg-thumb[data-slide-id="s3"]')!.getAttribute("aria-label")).toBe("スライド 3（AI が変更）");
  app.ui.canvas.selectSlide(2);
  expect([dots(".pg-thumb"), dots(".pg-slide-marker")]).toEqual([["s1"], ["s1"]]);
  // A look at the slide lasts until an agent writes to it again.
  app.ui.canvas.selectSlide(1);
  await app.write([notes("s3", "また")]);
  expect(dots(".pg-thumb")).toEqual(["s1", "s3"]);
});

it("takes the dots and the notice of a change away when it is taken back, and keeps those of another change", async () => {
  await app.write([notes("s2", "二")], { title: "一つ目" });
  await app.write([notes("s3", "三")], { title: "二つ目" });
  expect(app.ui.notice).toEqual({ kind: "info", text: "「二つ目」を反映しました" });
  app.ui.canvas.undo();
  await app.settle();
  expect(dots(".pg-thumb")).toEqual(["s2"]);
  expect(toast()).toBeNull();
});

it("tells of a change that arrives with its two buttons, and keeps the notice through a further write", async () => {
  const changeId = await app.write([notes("s2", "二")], { title: "ノートを書く" });
  expect(toast()!.querySelector(".pg-notice-text")!.textContent).toBe("「ノートを書く」を反映しました");
  const shown = toast();
  toastButton("元に戻す").focus();
  await app.write([notes("s3", "三")], { title: "ノートを全部書く", changeId });
  expect(toast()).toBe(shown);
  expect(document.activeElement).toBe(toastButton("元に戻す"));
  expect(app.ui.notice?.text).toBe("「ノートを全部書く」を反映しました");
  toastButton("元に戻す").click();
  await app.settle();
  expect([notesOf(1), notesOf(2)]).toEqual(["", ""]);
  expect(toast()).toBeNull();
  expect(document.activeElement).toBe(root.querySelector(".pg-canvas"));
});

it("takes the notice of a change away when the host connects the changes again, as its buttons speak of the ones before", async () => {
  await app.write([notes("s1", "一")]);
  expect(app.ui.notice).toBeDefined();
  app.ui.followChanges({ subscribe: () => () => {}, list: () => [], compare: () => undefined, takeBack: () => {} });
  expect(app.ui.notice).toBeUndefined();
});

it("opens the comparison from the notice, which then goes", async () => {
  const id = await app.write([notes("s2", "二")]);
  toastButton("確認する").click();
  await app.settle();
  expect(root.dataset.comparing).toBe(id);
  expect(toast()).toBeNull();
  // The person is looking at the change, so a further write needs no notice.
  await app.write([notes("s3", "三")], { changeId: id });
  expect(toast()).toBeNull();
  await app.write([notes("s1", "一")], { title: "別の変更" });
  expect(app.ui.notice?.text).toBe("「別の変更」を反映しました");
  // Taking that one back from its notice leaves the keyboard in the comparison.
  toastButton("元に戻す").focus();
  toastButton("元に戻す").click();
  await app.settle();
  expect([notesOf(0), root.dataset.comparing]).toEqual(["", id]);
  expect(document.activeElement).toBe(root.querySelector(".pg-compare-switch"));
});

it("says in the editor's words that a change could not be taken back, until it can", async () => {
  await app.write([notes("s2", "二")], { title: "ノートを書く" });
  const error = vi.spyOn(console, "error").mockImplementation(() => {});
  vi.spyOn(app.tools.changes, "revert").mockImplementationOnce(() => {
    throw new Error("The host is gone.");
  });
  cardButton("ノートを書く", "元に戻す").click();
  await app.settle();
  expect(app.ui.notice).toEqual({ kind: "error", text: expect.stringContaining("元に戻せませんでした。") });
  expect(error).toHaveBeenCalledWith("The change of the AI could not be taken back:", expect.any(Error));
  expect(cards()).toMatchObject([{ said: [], buttons: BOTH }]);
  cardButton("ノートを書く", "元に戻す").click();
  await app.settle();
  expect([notesOf(1), app.ui.notice]).toEqual(["", undefined]);
});

it("keeps the card of a layout that a slide of the person uses, says what to do, and takes it back after that", async () => {
  await app.write([{ type: "addStandardMaster", id: "m" }], { title: "デザインを追加" });
  const { editor } = app.ui.canvas;
  const masterLayoutId = editor.deck.masterLayouts!.at(-1)!.id;
  const layoutOf = (id: string | null) =>
    expect(editor.transact({ operations: [{ type: "setSlideProps", slideId: "s1", props: { masterLayoutId: id } }] }).ok).toBe(true);
  const before = editor.deck.slides[0]!.masterLayoutId ?? null;
  layoutOf(masterLayoutId);
  await app.settle();
  vi.spyOn(console, "error").mockImplementation(() => {});
  cardButton("デザインを追加", "元に戻す").click();
  await app.settle();
  expect(app.ui.notice).toMatchObject({ kind: "error", text: expect.stringContaining("先に別のレイアウトに変えてください") });
  expect(cards()).toMatchObject([{ title: "デザインを追加", buttons: BOTH }]);
  layoutOf(before);
  await app.settle();
  cardButton("デザインを追加", "元に戻す").click();
  await app.settle();
  expect(app.ui.notice).toBeUndefined();
  expect(editor.deck.masterLayouts?.some(({ id }) => id === masterLayoutId) ?? false).toBe(false);
});

it("shows the changes of the document that is open", async () => {
  const id = await app.write([notes("s2", "二")]);
  cardButton("変更", "確認する").click();
  await app.settle();
  expect(root.dataset.comparing).toBe(id);
  await app.ui.open(app.ui.save());
  await app.settle();
  expect([cards(), dots(".pg-thumb"), root.dataset.comparing]).toEqual([[], [], undefined]);
  await app.write([notes("s1", "一")], { title: "開いたあと" });
  expect(cards()).toMatchObject([{ title: "開いたあと" }]);
});

it("warns on the card of a change that the person edited, and leads to the comparison from its notice", async () => {
  await app.write([notes("s1", "一")], { title: "ノートを書く" });
  const warnings = () => [...root.querySelectorAll<HTMLElement>(".pg-change-card .pg-compare-warning:not([hidden])")];
  const toastButtons = () => [...toast()!.querySelectorAll("button")].map((button) => button.textContent);
  expect([warnings(), toastButtons()]).toEqual([[], BOTH]);
  // A screen reader reads a description also from a hidden node, so the button names the warning only while it shows.
  expect(description(cardButton("ノートを書く", "元に戻す"))).toEqual(["ノートを書く"]);
  toastButton("元に戻す").focus();
  await type("s1", "一、人の続き");
  expect(warnings().map((node) => node.textContent)).toEqual([WARNING]);
  expect(warnings()[0]!.nextElementSibling).toBe(root.querySelector(".pg-change-actions"));
  expect(description(cardButton("ノートを書く", "元に戻す"))).toEqual(["ノートを書く", WARNING]);
  expect(description(cardButton("ノートを書く", "確認する"))).toEqual(["ノートを書く"]);
  // The notice is still there, and the keyboard goes to the button that is left.
  expect(toastButtons()).toEqual(["確認する"]);
  expect(document.activeElement).toBe(toastButton("確認する"));
  app.ui.canvas.undo();
  await app.settle();
  expect([warnings(), toastButtons()]).toEqual([[], BOTH]);
});

it("never covers an error that waits for the person with the notice of a change", async () => {
  app.ui.notify({ kind: "error", text: "編集が失われました。" });
  await app.write([notes("s2", "二")], { title: "ノートを書く" });
  expect(app.ui.notice).toEqual({ kind: "error", text: "編集が失われました。" });
  // The list and the dots tell of the change.
  expect([cards().length, dots(".pg-thumb")]).toEqual([1, ["s2"]]);
  toastButton("閉じる").click();
  await app.write([notes("s3", "三")], { title: "次の変更" });
  expect(app.ui.notice?.text).toBe("「次の変更」を反映しました");
});

it("keeps the keyboard in the notice when another change takes its place, on the button that takes nothing back", async () => {
  await app.write([notes("s2", "二")], { title: "一つ目" });
  toastButton("元に戻す").focus();
  await app.write([notes("s3", "三")], { title: "二つ目" });
  expect(app.ui.notice?.text).toBe("「二つ目」を反映しました");
  expect(document.activeElement).toBe(toastButton("確認する"));
});

it("shows no quotation marks around a request without words", async () => {
  vi.spyOn(app.tools.changes, "list").mockReturnValue([{ id: "c", title: "変更", request: " ", summary: "", parts: [] }]);
  await app.write([notes("s1", "一")]);
  expect(cards()).toMatchObject([{ title: "変更", request: undefined }]);
});

it("marks a collapsed section that hides a slide with a dot", async () => {
  app.ui.canvas.execute([
    {
      type: "setDeckProps",
      props: {
        sections: [
          { id: "a", name: "前半", slideIds: ["s1"] },
          { id: "b", name: "後半", slideIds: ["s2", "s3"] },
        ],
      },
    },
  ] as never);
  const header = (id: string) => root.querySelector<HTMLElement>(`.pg-section-header[data-section-id="${id}"]`)!;
  const toggle = () => header("b").querySelector<HTMLButtonElement>(".pg-section-toggle")!;
  await app.write([notes("s3", "三")]);
  expect(header("b").hasAttribute("data-unseen")).toBe(false);
  toggle().click();
  expect([header("a"), header("b")].map((node) => node.hasAttribute("data-unseen"))).toEqual([false, true]);
  expect(header("b").querySelector(".pg-section-title")!.getAttribute("aria-label")).toBe("セクション: 後半（AI が変更）");
  toggle().click();
  expect(header("b").hasAttribute("data-unseen")).toBe(false);
  toggle().click();
  app.ui.canvas.selectSlide(2);
  expect(header("b").hasAttribute("data-unseen")).toBe(false);
});

it("keeps the selection bubble hidden during comparison updates and restores it when comparison closes", async () => {
  app.ui.canvas.insertBasic("text");
  app.ui.canvas.exitMode("text");
  const bubble = () => root.querySelector<HTMLElement>(".pg-bubble")!;
  expect(bubble().hidden).toBe(false);
  await app.write([notes("s1", "一")], { title: "変更" });
  toastButton("確認する").click();
  await app.settle();
  expect(bubble().hidden).toBe(true);
  // A document update while comparing must not reveal the bubble behind the comparison pane.
  await app.write([notes("s2", "二")], { title: "追加" });
  expect(bubble().hidden).toBe(true);
  root
    .querySelector<HTMLElement>(".pg-compare-pane")!
    .dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true }));
  await app.settle();
  expect(bubble().hidden).toBe(false);
});

it("ignores an older comparison reply that resolves after a newer one", async () => {
  await app.write([notes("s1", "一")], { title: "一つ目" });
  await app.write([notes("s2", "二")], { title: "二つ目" });
  const [second, first] = app.tools.changes.list();
  const realCompare = app.tools.changes.compare.bind(app.tools.changes);
  let resolveFirst!: (value: ReturnType<typeof realCompare>) => void;
  const firstPending = new Promise<ReturnType<typeof realCompare>>((resolve) => {
    resolveFirst = resolve;
  });
  vi.spyOn(app.tools.changes, "compare").mockImplementation((id) => (id === first!.id ? (firstPending as never) : realCompare(id)));
  cardButton("一つ目", "確認する").click();
  cardButton("二つ目", "確認する").click();
  await app.settle();
  expect(root.querySelector(".pg-compare-bar-title")?.textContent).toBe("二つ目");
  resolveFirst(realCompare(first!.id));
  await app.settle();
  expect(root.querySelector(".pg-compare-bar-title")?.textContent).toBe("二つ目");
  expect(second!.title).toBe("二つ目");
});
