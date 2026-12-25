// @vitest-environment happy-dom
// The person edits in the view while the document changes in the extension host, such as by an agent's write. The view
// and the host talk by messages, so an edit can be on its way when the other change commits. The host here is the
// extension's own open document and edit handler, with VS Code's undo stack kept by the test.
//
// The tests share one view, as the webview module starts once. Each opens its own document in it.
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type Operation,
} from "@ptica/extension-office/model";
import { beforeAll, beforeEach, expect, it, vi } from "vitest";
import { connectView, ExtensionHost, settle } from "../../../tests/fixtures/extension-host.ts";
import { snapshot } from "./open-documents.ts";

const box = (id: string, text: string, y = 0) =>
  createTextBox(id, createFrame(0, y, 3000000, 1000000), createTextBody([createParagraph([createTextRun(text)])]));
const deck = () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s1", [box("a", "Hello"), box("b", "Other", 2000000)]), createSlide("s2", [box("c", "Second")]));
  return deck;
};
const plain = (text: string) => createTextBody([createParagraph([createTextRun(text)])]);
const setText = (elementId: string, text: string): Operation => ({ type: "setElementProps", elementId, props: { text: plain(text) } });
const moveTo = (elementId: string, x: number): Operation => ({
  type: "setElementProps",
  elementId,
  props: { frame: createFrame(x, 0, 3000000, 1000000) },
});

const host = new ExtensionHost();

const shape = (id: string) => document.querySelector<HTMLElement>(`.pg-canvas .cx-element[data-element-id="${id}"]`)!;
/** The text that the view draws, without the zero-width space that keeps an empty line's height. */
const shown = (id: string) => shape(id)?.querySelector(".cx-text")?.textContent?.replaceAll("\u200b", "");
const editable = () => document.querySelector<HTMLElement>('.pg-canvas [contenteditable="true"]');
const errors = () => document.querySelector(".pg-notice-error .pg-notice-text")?.textContent ?? "";
const closeNotice = () => document.querySelector<HTMLElement>(".pg-notice-close");
const pointer = (type: string, target: Element, x: number) =>
  target.dispatchEvent(new PointerEvent(type, { bubbles: true, cancelable: true, button: 0, pointerId: 1, clientX: x, clientY: 10 }));
/** Starts editing the text of a shape, with the caret at its end. */
function edit(id: string): void {
  pointer("pointerdown", shape(id), 5);
  pointer("pointerup", shape(id), 5);
  document.querySelector(".pg-canvas")!.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true, cancelable: true }));
  expect(editable()).not.toBeNull();
}
/** Types a character at the caret, as a key does. */
function type(text: string): void {
  editable()!.dispatchEvent(new InputEvent("beforeinput", { inputType: "insertText", data: text, bubbles: true, cancelable: true }));
}

/** Ends a composition with the text, which happy-dom's event does not carry. */
function compose(data: string): void {
  editable()!.dispatchEvent(Object.defineProperty(new CompositionEvent("compositionend", { bubbles: true }), "data", { value: data }));
}

// Loading the view with the Office extension and drawing its canvas in happy-dom takes about a second alone, and several
// times that under the concurrent load of a full check.
beforeAll(async () => {
  connectView(host);
  document.body.innerHTML = '<div id="app"></div>';
  await host.open(deck());
  await import("./webview.ts");
  await vi.waitFor(() => expect(shown("a")).toBe("Hello"), { timeout: 20_000 });
}, 30_000);

beforeEach(async () => {
  if (editable()) editable()!.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true }));
  await settle();
  await host.open(deck());
  host.post({ kind: "state", state: snapshot(host.model, host.view, true) });
  await settle();
  // An undo can have left the view on the other slide.
  document.querySelector<HTMLElement>(".pg-thumb")!.click();
  expect([shown("a"), shown("b")]).toEqual(["Hello", "Other"]);
  for (let close = closeNotice(); close; close = closeNotice()) close.click();
  host.requests.length = 0;
});

it.each(["patch", "state"] as const)("keeps typing that crosses a change of another element, sent as a %s", async (as) => {
  edit("a");
  const committed = host.commit([setText("b", "By the agent")], { as });
  type("1");
  type("2");
  await committed;
  await settle();
  type("3");
  await settle();
  expect([host.text("a"), host.text("b")]).toEqual(["Hello123", "By the agent"]);
  expect([shown("a"), shown("b")]).toEqual(["Hello123", "By the agent"]);
  expect(errors()).toBe("");
});

it("keeps what the person types over a change of the same text, and the change of the shape's place", async () => {
  edit("a");
  const committed = host.commit([setText("a", "A much longer text of the agent"), moveTo("a", 500000)]);
  type("1");
  await committed;
  await settle();
  type("2");
  await settle();
  expect(host.text("a")).toBe("Hello12");
  expect(host.frameX("a")).toBe(500000);
  expect(shown("a")).toBe("Hello12");
  expect(errors()).toBe("");
});

it("keeps the caret in the middle of a text while other changes arrive", async () => {
  edit("a");
  for (let i = 0; i < 3; i++)
    editable()!.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowLeft", bubbles: true, cancelable: true }));
  type("1");
  const first = host.commit([setText("b", "First")]);
  type("2");
  await first;
  await settle();
  const second = host.commit([setText("a", "The agent's")], { as: "state" });
  type("3");
  await second;
  await settle();
  type("4");
  await settle();
  expect(host.text("a")).toBe("He1234llo");
  expect(host.text("b")).toBe("First");
});

it("says once that an edit lost its shape, and keeps the edits of others", async () => {
  edit("a");
  const committed = host.commit([{ type: "deleteElement", elementId: "a" }]);
  type("1");
  type("2");
  await committed;
  await settle();
  expect(host.text("a")).toBeUndefined();
  expect(shape("a")).toBeNull();
  expect(errors()).toBe("一部の編集を反映できませんでした。ほかの変更と重なりました。文書を確かめて、足りない編集をやり直してください。");
  const version = host.session.editor.version;
  edit("b");
  type("!");
  await settle();
  expect([host.text("b"), host.session.editor.version]).toEqual(["Other!", version + 1]);
});

it("makes one undo step of typing, and undoes only the typing after another change", async () => {
  edit("a");
  for (const character of "ab") {
    type(character);
    await settle();
  }
  expect([host.text("a"), host.done]).toEqual(["Helloab", 1]);
  const committed = host.commit([setText("b", "By the agent")]);
  type("c");
  await committed;
  await settle();
  type("d");
  await settle();
  expect([host.text("a"), host.done]).toEqual(["Helloabcd", 3]);
  editable()!.dispatchEvent(new KeyboardEvent("keydown", { key: "z", ctrlKey: true, bubbles: true, cancelable: true }));
  await settle();
  expect([host.text("a"), host.text("b")]).toEqual(["Helloab", "By the agent"]);
  expect(shown("a")).toBe("Helloab");
});

it("goes to the slide that an undo of the host changed, and stays while an agent changes another slide", async () => {
  const position = () => document.querySelector(".pg-footer .pg-slide-position")!.textContent;
  const selected = () => [...document.querySelectorAll<HTMLElement>(".pg-selection")].map((node) => node.dataset.elementId);
  await host.commit([setText("c", "By the agent")]);
  await settle();
  expect(position()).toBe("1 / 2");
  host.edits[--host.done]!.undo();
  await settle();
  expect([position(), shown("c"), selected()]).toEqual(["2 / 2", "Second", ["c"]]);
});

it("says what an export of a command could not reproduce, and goes to its slide", async () => {
  const lost = { severity: "warning", code: "custom-rasterized", message: "", path: ["slides", 1, "elements", 0] };
  host.post({ kind: "exported", made: { deck: host.session.editor.deck, diagnostics: [lost] } });
  await settle();
  expect(document.querySelector(".pg-notice-text")!.textContent).toBe("PowerPoint を書き出しました。再現できなかったもの 1 件");
  document.querySelector<HTMLElement>(".pg-notice-action")!.click();
  document.querySelector<HTMLElement>("button.pg-export-loss")!.click();
  expect(document.querySelector(".pg-footer .pg-slide-position")!.textContent).toBe("2 / 2");
  host.post({ kind: "exported", made: { format: "KPI JSON" } });
  await settle();
  expect(document.querySelector(".pg-notice-text")!.textContent).toBe("KPI JSON を書き出しました");
});

it("holds a change until a drag ends, and then has the drag and the change", async () => {
  pointer("pointerdown", shape("a"), 10);
  pointer("pointermove", shape("a"), 60);
  await host.commit([setText("a", "By the agent"), setText("b", "By the agent")]);
  await settle();
  expect(shown("b")).toBe("Other");
  pointer("pointermove", shape("a"), 110);
  pointer("pointerup", shape("a"), 110);
  await settle();
  expect(host.frameX("a")).toBeGreaterThan(0);
  expect([host.text("a"), host.text("b")]).toEqual(["By the agent", "By the agent"]);
  expect([shown("a"), shown("b")]).toEqual(["By the agent", "By the agent"]);
  expect(errors()).toBe("");
});

it("holds a change until a composition ends, and then has the composed text and the change", async () => {
  edit("a");
  editable()!.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true }));
  await host.commit([setText("a", "By the agent"), setText("b", "By the agent")], { as: "state" });
  await settle();
  expect(shown("b")).toBe("Other");
  compose("変換");
  await settle();
  type("!");
  await settle();
  expect([host.text("a"), host.text("b")]).toEqual(["Hello変換!", "By the agent"]);
  expect([shown("a"), shown("b")]).toEqual(["Hello変換!", "By the agent"]);
});

it("shows a change that waited for a composition which made the text that it changed shorter", async () => {
  edit("a");
  for (let i = 0; i < 5; i++)
    editable()!.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowLeft", shiftKey: true, bubbles: true, cancelable: true }));
  editable()!.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true }));
  const { paragraphs } = plain("By the agent");
  await host.commit([{ type: "replaceText", elementId: "a", from: 0, to: 5, paragraphs }, setText("b", "By the agent")]);
  await settle();
  compose("変");
  await settle();
  expect([host.text("a"), host.text("b")]).toEqual(["変", "By the agent"]);
  expect([shown("a"), shown("b")]).toEqual(["変", "By the agent"]);
  expect(errors()).toBe("");
});

it("drops an edit that the host does not take, and keeps the one after it", async () => {
  const propose = host.session.editor.propose.bind(host.session.editor);
  vi.spyOn(host.session.editor, "propose").mockImplementationOnce((input) => ({
    ...propose(input),
    preview: null,
    operations: null,
    errors: [{ severity: "error", code: "invalid-operation", message: "Invalid operation.", path: [] }],
  }));
  edit("a");
  type("1");
  document.dispatchEvent(new Event("selectionchange"));
  edit("b");
  type("2");
  await settle();
  expect([host.text("a"), host.text("b")]).toEqual(["Hello", "Other2"]);
  expect([shown("a"), shown("b")]).toEqual(["Hello", "Other2"]);
});

it("keeps the reason why an edit was refused in view when the person drags as it arrives", async () => {
  const propose = host.session.editor.propose.bind(host.session.editor);
  vi.spyOn(host.session.editor, "propose").mockImplementationOnce((input) => ({
    ...propose(input),
    preview: null,
    operations: null,
    errors: [{ severity: "error", code: "invalid-operation", message: "Invalid operation.", path: [] }],
  }));
  edit("a");
  type("1");
  editable()!.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true }));
  pointer("pointerdown", shape("b"), 10);
  pointer("pointermove", shape("b"), 60);
  await settle();
  expect(errors()).toBe("編集を反映できませんでした。もう一度試してください。");
  // The document that came with the refusal shows only now.
  pointer("pointerup", shape("b"), 60);
  await settle();
  expect(shown("a")).toBe("Hello");
  expect(host.frameX("b")).toBeGreaterThan(0);
  expect(errors()).toBe("編集を反映できませんでした。もう一度試してください。");
});

it("lands an agent's write while the person types elsewhere, and one undo removes it alone", async () => {
  edit("a");
  type("1");
  const written = host.write([{ type: "setPlainText", elementId: "b", text: "By the agent" }]);
  type("2");
  await written;
  await settle();
  type("3");
  await settle();
  expect([shown("a"), shown("b")]).toEqual(["Hello123", "By the agent"]);
  expect([host.text("a"), host.text("b")]).toEqual(["Hello123", "By the agent"]);
  // The typing before the write, the write, and the typing after it are steps of one history.
  host.edits[--host.done]!.undo();
  host.edits[--host.done]!.undo();
  await settle();
  expect([shown("a"), shown("b")]).toEqual(["Hello12", "Other"]);
  expect(host.session.changes.list()).toMatchObject([{ latest: false }]);
});

it("holds an agent's write until a composition ends, and then refuses it where the person wrote", async () => {
  const read = host.session.editor.version;
  await host.session.run("read_deck", {});
  edit("a");
  editable()!.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true }));
  const elsewhere = host.write([{ type: "setPlainText", elementId: "b", text: "By the agent" }], read);
  const same = expect(host.write([{ type: "setPlainText", elementId: "a", text: "By the agent" }], read)).rejects.toMatchObject({
    body: { code: "edit-conflict", conflicts: [{ target: "element:a" }] },
  });
  await settle();
  expect(host.text("b")).toBe("Other");
  compose("変換");
  await elsewhere;
  await same;
  await settle();
  expect([host.text("a"), host.text("b")]).toEqual(["Hello変換", "By the agent"]);
});

it("shows the document of the host after a refusal that arrives while the person composes text on top of the refused edit", async () => {
  const propose = host.session.editor.propose.bind(host.session.editor);
  vi.spyOn(host.session.editor, "propose").mockImplementationOnce((input) => ({
    ...propose(input),
    preview: null,
    operations: null,
    errors: [{ severity: "error", code: "invalid-operation", message: "Invalid operation.", path: [] }],
  }));
  edit("a");
  type("1");
  editable()!.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true }));
  await settle();
  compose("変換");
  await settle();
  // The person goes on with the text that the view shows, so the words of the refused edit go to the host again.
  expect(host.text("a")).toBe("Hello1変換");
  expect(shown("a")).toBe("Hello1変換");
  expect(errors()).toBe("編集を反映できませんでした。もう一度試してください。");
  await host.commit([setText("b", "By the agent")]);
  await settle();
  expect([shown("a"), shown("b")]).toEqual(["Hello1変換", "By the agent"]);
});

it("keeps the historical comparison after an edit and tells the view when Undo is no longer available", async () => {
  const heard: unknown[] = [];
  const listen = ({ data }: MessageEvent) => data.kind === "changes" && heard.push(data);
  window.addEventListener("message", listen);
  const id = await host.write([{ type: "setPlainText", elementId: "b", text: "By the agent" }]);
  edit("a");
  type("1");
  await settle();
  expect(host.session.changes.compare(id)?.latest).toBe(false);
  await settle();
  window.removeEventListener("message", listen);
  expect([shown("a"), shown("b")]).toEqual(["Hello1", "By the agent"]);
  expect(heard).toEqual([{ kind: "changes", arrived: { id, slides: ["s1"], elsewhere: false } }, { kind: "changes" }]);
});

it("keeps an image whose slide was deleted, for the version that brings the slide back", async () => {
  const bytes = new Uint8Array([1, 2, 3]);
  const asset = { id: "photo", kind: "image", mimeType: "image/png", uri: "asset:photo", pixelWidth: 8, pixelHeight: 4 } as const;
  host.model.stagedImages.photo = bytes;
  const place = { type: "addImage", slideId: "s2", id: "picture", assetId: "photo", rect: { x: 0, y: 0, width: 80, height: 40 } };
  const placed = await host.session.run(
    "edit_deck",
    { baseVersion: host.session.editor.version, title: "Photo", edits: [place] },
    { assets: [asset] },
  );
  expect(placed.ok).toBe(true);
  delete host.model.stagedImages.photo;
  await host.write([
    { type: "deleteSlide", slideId: "s2" },
    { type: "deleteAsset", assetId: "photo" },
  ]);
  const step = host.done;
  // Undo and redo show versions of their own images, and the last one has none.
  host.edits[step - 1]!.undo();
  host.edits[step - 1]!.redo();
  expect(host.model.document.data.images).toEqual({});
  host.edits[step - 1]!.undo();
  expect(host.session.editor.deck.assets).toEqual([asset]);
  expect(host.model.document.data.images.photo).toBe(bytes);
});

it("lets a write that is not the person's wait for a drag, and gives up on a composition that lasts", async () => {
  pointer("pointerdown", shape("a"), 10);
  pointer("pointermove", shape("a"), 60);
  let ready = false;
  const waiting = host.ask("flush", { agent: true }).then(() => (ready = true));
  await settle();
  expect([ready, await host.ask("idle")]).toEqual([false, false]);
  pointer("pointerup", shape("a"), 60);
  await waiting;
  // The drag has reached the host by then.
  expect(host.frameX("a")).toBeGreaterThan(0);

  edit("b");
  editable()!.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true }));
  const now = performance.now.bind(performance);
  let skipped = 0;
  vi.spyOn(performance, "now").mockImplementation(() => now() + skipped);
  const refused = expect(host.ask("flush", { agent: true })).rejects.toMatchObject({ code: "editor-busy" });
  await settle();
  skipped = 60_000;
  await refused;
  vi.restoreAllMocks();
  compose("");
});
