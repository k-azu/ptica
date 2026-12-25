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

it("lists the changes in the AI tab, the one written last first, each with its request and its comparison button", async () => {
  const list = root.querySelector<HTMLElement>(".pg-changes")!;
  expect(root.querySelector(`#${CSS.escape(list.getAttribute("aria-labelledby")!)}`)!.textContent).toBe("AI の変更履歴");
  expect([list.querySelector<HTMLElement>(".pg-changes-empty:not([hidden])")?.textContent, cards()]).toEqual(["まだありません。", []]);
  const first = await app.write([notes("s1", "一")], { title: "一つ目", request: "一つ目を頼む" });
  await app.write([notes("s2", "二")], { title: "二つ目" });
  expect(list.querySelector(".pg-changes-empty:not([hidden])")).toBeNull();
  expect(cards()).toEqual([
    { title: "二つ目", request: undefined, said: [], buttons: ["確認する"] },
    { title: "一つ目", request: "「一つ目を頼む」", said: [], buttons: ["確認する"] },
  ]);
  // The buttons of every card say the same, so a screen reader reads the title of the change with them.
  const described = document.getElementById(cardButton("一つ目", "確認する").getAttribute("aria-describedby")!)!;
  expect(described.querySelector(".pg-change-title")!.textContent).toBe("一つ目");
  await app.write([notes("s1", "一の続き")], { title: "一つ目", request: "一つ目を頼む", changeId: first });
  expect(cards().map(({ title }) => title)).toEqual(["一つ目", "二つ目", "一つ目"]);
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
  app.ui.followChanges({ subscribe: () => () => {}, list: () => [], compare: () => undefined });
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
  expect(document.activeElement).toBe(root.querySelector(".pg-compare-outlines input"));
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

it("keeps the notice of a change until the person has closed the error over it", async () => {
  app.ui.notify({ kind: "error", text: "編集が失われました。" });
  await app.write([notes("s2", "二")], { title: "ノートを書く" });
  expect(app.ui.notice).toEqual({ kind: "error", text: "編集が失われました。" });
  // The list and the dots tell of the change.
  expect([cards().length, dots(".pg-thumb")]).toEqual([1, ["s2"]]);
  await app.write([notes("s3", "三")], { title: "次の変更" });
  root.querySelector<HTMLButtonElement>(".pg-notice-close")!.click();
  expect(app.ui.notice).toEqual({ kind: "change", text: "「次の変更」を反映しました" });
});

it("keeps the keyboard in the notice when another change takes its place, on the button that takes nothing back", async () => {
  await app.write([notes("s2", "二")], { title: "一つ目" });
  toastButton("元に戻す").focus();
  await app.write([notes("s3", "三")], { title: "二つ目" });
  expect(app.ui.notice?.text).toBe("「二つ目」を反映しました");
  expect(document.activeElement).toBe(toastButton("確認する"));
});

it("shows no quotation marks around a request without words", async () => {
  vi.spyOn(app.tools.changes, "list").mockReturnValue([
    { id: "c", latest: false, undone: false, version: 1, title: "変更", request: " ", summary: "", parts: [] },
  ]);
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
  const toggle = () => header("b").querySelector<HTMLButtonElement>(".pg-section-title")!;
  await app.write([notes("s3", "三")]);
  expect(header("b").hasAttribute("data-unseen")).toBe(false);
  toggle().click();
  expect([header("a"), header("b")].map((node) => node.hasAttribute("data-unseen"))).toEqual([false, true]);
  expect(header("b").querySelector(".pg-section-title")!.getAttribute("aria-label")).toBe("セクション: 後半 2枚（AI が変更）");
  toggle().click();
  expect(header("b").hasAttribute("data-unseen")).toBe(false);
  toggle().click();
  app.ui.canvas.selectSlide(2);
  expect(header("b").hasAttribute("data-unseen")).toBe(false);
});

it("keeps the selection bubble hidden during comparison updates and restores it when comparison closes", async () => {
  app.ui.canvas.insert({ kind: "text" });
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

it("keeps history read only and drops the notice shortcut after a later edit", async () => {
  await app.write([notes("s2", "AI")]);
  const stale = toastButton("元に戻す");
  expect(root.querySelector<HTMLButtonElement>('button[aria-label="元に戻す"]')!.title).toContain("変更");
  app.ui.canvas.editor.transact({ operations: [{ type: "setSlideProps", slideId: "s2", props: { notes: "mine" } }] });
  await app.settle();
  expect(toastButton("元に戻す")).toBeUndefined();
  stale.click();
  await app.settle();
  expect(notesOf(1)).toBe("mine");
  cardButton("変更", "確認する").click();
  await app.settle();
  expect(root.querySelector(".pg-compare-row")?.textContent).toContain("AI");
  expect(root.querySelector(".pg-compare-row")?.textContent).not.toContain("mine");
});

it("drops the dot and the notice of a change that the person undid, and keeps the dot of a slide that another change wrote to", async () => {
  await app.write([notes("s2", "一")], { title: "一つ目" });
  await app.write([notes("s2", "二"), notes("s3", "二")], { title: "二つ目" });
  expect(dots(".pg-thumb")).toEqual(["s2", "s3"]);
  app.ui.canvas.undo();
  await app.settle();
  expect([dots(".pg-thumb"), toast()]).toEqual([["s2"], null]);
  app.ui.canvas.undo();
  await app.settle();
  expect(dots(".pg-thumb")).toEqual([]);
  // The history keeps both.
  expect(cards().map(({ title }) => title)).toEqual(["二つ目", "一つ目"]);
});
