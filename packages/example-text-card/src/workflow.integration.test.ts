// @vitest-environment happy-dom

import { SlideCanvas } from "@ptica/canvas";
import { officeExtension } from "@ptica/extension-office";
import { Editor, getTextBody } from "@ptica/extension-office/app-api";
import { createEmptyDeck, createFrame, createSlide, points, setPlainText } from "@ptica/extension-office/model";
import { createDeckTools } from "@ptica/llm-tools";
import { createSlideSdk } from "@ptica/sdk";
import { strFromU8, unzipSync } from "fflate";
import { afterEach, expect, it } from "vitest";
import { loadDocument, officeSdk } from "../../../tests/fixtures/office-sdk.ts";
import { createTextCard, createTextCardExtensions, TEXT_CARD_ID, textCardExtension } from "./index.ts";
import { textCardEditorExtension } from "./ui.ts";

const mounted: SlideCanvas[] = [];
afterEach(() => {
  for (const canvas of mounted.splice(0)) canvas.dispose();
  document.body.replaceChildren();
});
function sample() {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createTextCard("card", createFrame(100000, 100000, 4000000, 2200000))]));
  return deck;
}
function setup() {
  const editor = new Editor(sample(), { extensions: createTextCardExtensions() });
  const root = document.createElement("div");
  document.body.append(root);
  const { renderers, canvas: options } = textCardEditorExtension;
  const canvas = new SlideCanvas(root, { editor, customRenderers: renderers, plugins: options.plugins });
  mounted.push(canvas);
  return { editor, root, canvas, tools: createDeckTools(editor) };
}
function plain(editor: Editor, name: string) {
  return getTextBody(editor.deck, "card", undefined, name)
    .paragraphs.map((p) => p.inlines.map((i) => (i.type === "text" ? i.text : "\n")).join(""))
    .join("\n");
}
it("runs capability discovery, a proposal alongside a person's edit, acceptance and undo without naming the extension in the core", () => {
  const { editor, tools } = setup();
  const capabilities = JSON.parse(tools.execute("get_extensions", {}).content);
  expect(capabilities.commands.some((c: { name: string }) => c.name === "example.textCard.title")).toBe(true);
  expect(JSON.parse(tools.execute("read_deck", { includeElements: true }).content).slides[0].elements[0].textSlots.title).toBe("見出し");
  const response = tools.execute("propose_extension", {
    baseVersion: 0,
    command: "example.textCard.title",
    arguments: { elementId: "card", text: "AIの見出し" },
    label: "見出し",
  });
  expect(response.isError, response.content).toBe(false);
  expect(plain(editor, "title")).toBe("見出し");
  // A person edits another target meanwhile. An edit to the same card would conflict.
  editor.transact({ operations: [{ type: "setSlideProps", slideId: editor.deck.slides[0]!.id, props: { notes: "人間のメモ" } }] });
  const before = editor.deck;
  expect(tools.accept(JSON.parse(response.content).proposalId).ok).toBe(true);
  expect(plain(editor, "title")).toBe("AIの見出し");
  expect(editor.deck.slides[0]!.notes).toBe("人間のメモ");
  editor.undo();
  expect(editor.deck).toEqual(before);
});
it("本文領域を直接編集して部分書式・Undo・別の領域への切替を行える", () => {
  const { canvas, root, editor } = setup();
  const title = root.querySelector<HTMLElement>('[data-text-slot="title"]')!;
  title.dispatchEvent(new MouseEvent("mousedown", { detail: 2, button: 0, bubbles: true, cancelable: true }));
  expect(canvas.text.targets()[0]?.textSlot).toBe("title");
  canvas.text.setSelection(0, 2);
  canvas.text.format({ bold: true });
  expect(getTextBody(editor.deck, "card", undefined, "title").paragraphs[0]!.inlines[0]!.style.bold).toBe(true);
  canvas.undo();
  canvas.startEditing("card", { textSlot: "body" });
  canvas.text.setSelection(0, 2);
  root
    .querySelector('[data-text-slot="body"]')!
    .dispatchEvent(new InputEvent("beforeinput", { inputType: "insertText", data: "入力", bubbles: true, cancelable: true }));
  expect(plain(editor, "body")).toBe("入力");
  expect(plain(editor, "title")).toBe("見出し");
});
it("inserts a 320 x 180 pt card centered on the slide with the canvas key through the definition's create, and undoes it", () => {
  const { canvas, root, editor } = setup();
  root
    .querySelector(".pg-canvas")!
    .dispatchEvent(new KeyboardEvent("keydown", { key: "T", code: "KeyT", altKey: true, shiftKey: true, bubbles: true, cancelable: true }));
  const card = editor.deck.slides[0]!.elements[1]!;
  expect(card).toMatchObject({ extension: TEXT_CARD_ID, frame: createFrame(points(320), points(180), points(320), points(180)) });
  expect(editor.deck.slideSize).toEqual({ cx: points(960), cy: points(540) });
  expect(canvas.state.selection).toEqual([card.id]);
  canvas.undo();
  expect(editor.deck.slides[0]!.elements).toHaveLength(1);
});
it("保存と未登録での再読込を保ち、PPTXへネイティブ文字を決定的に出力する", async () => {
  const { editor } = setup();
  editor.transact({ operations: setPlainText(editor.deck, { elementId: "card", textSlot: "title" }, "保存した見出し") });
  const loaded = new Editor(loadDocument(officeSdk.saveDocument(editor.deck, {})).deck);
  expect(loaded.deck).toEqual(editor.deck);
  const sdk = createSlideSdk(officeExtension, textCardExtension);
  const first = await sdk.exportPptx(sdk.storeDocument(loaded.deck)),
    second = await sdk.exportPptx(sdk.storeDocument(loaded.deck));
  expect(first.data).toEqual(second.data);
  const xml = strFromU8(unzipSync(first.data)["ppt/slides/slide1.xml"]!);
  expect(xml).toContain("保存した見出し");
  expect(xml).toContain("<p:grpSp>");
  expect(first.diagnostics.some((d) => d.code === "custom-data-not-exported")).toBe(true);
});

it("拡張Commandを知らない汎用LLMツールも本文領域を編集できる", () => {
  const editor = new Editor(sample());
  const tools = createDeckTools(editor);
  const response = tools.execute("propose_edits", {
    baseVersion: 0,
    label: "汎用の本文編集",
    edits: [{ type: "setPlainText", elementId: "card", textSlot: "body", text: "汎用ツールの本文" }],
  });
  expect(response.isError, response.content).toBe(false);
  expect(tools.accept(JSON.parse(response.content).proposalId).ok).toBe(true);
  expect(plain(editor, "body")).toBe("汎用ツールの本文");
  expect(plain(editor, "title")).toBe("見出し");
});

it("an LLM adds a card whose body has several lines and an empty line", () => {
  const { tools, editor } = setup();
  const input = { title: "", body: "一行目\r\n\r\n三行目" };
  const response = tools.execute("propose_edits", {
    baseVersion: 0,
    label: "複数行",
    edits: [{ type: "addContent", slideId: "s", content: { type: "custom", extension: TEXT_CARD_ID, id: "multiline", width: 320, input } }],
  });
  expect(response.isError, response.content).toBe(false);
  expect(tools.accept(JSON.parse(response.content).proposalId).ok).toBe(true);
  const paragraphs = getTextBody(editor.deck, "multiline", undefined, "body").paragraphs;
  expect(paragraphs.map((p) => p.inlines.map((i) => (i.type === "text" ? i.text : "\n")).join(""))).toEqual(["一行目", "", "三行目"]);
  expect(paragraphs[1]!.endStyle.size).toBe(1800);
  expect(getTextBody(editor.deck, "multiline", undefined, "title").paragraphs[0]!.endStyle.size).toBe(2400);
});
