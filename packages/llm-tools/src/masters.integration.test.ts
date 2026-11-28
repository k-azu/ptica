import {
  addStandardMaster,
  createDeck,
  createEmptyDeck,
  createSlide,
  Editor,
  masterPlaceholder,
  resolveColor,
  slideTheme,
} from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { createDeckTools } from "./index.ts";

it("簡易IFでマスターのテーマ色を参照し、作成・部分編集・配色変更でも参照を保持する", () => {
  const deck = createDeck();
  deck.masters![0]!.theme!.colors.accent1 = "123456";
  const e = new Editor(deck),
    tools = createDeckTools(e);
  const accent = { kind: "theme", value: "accent1" };
  const submit = (edits: unknown[]) => {
    const result = tools.execute("propose_edits", { baseVersion: e.version, label: "配色", edits });
    expect(result.isError, result.content).toBe(false);
    expect(tools.accept(JSON.parse(result.content).proposalId).ok).toBe(true);
  };
  submit([
    { type: "addSlide", id: "s", masterLayoutId: "standard.layout6" },
    {
      type: "addContent",
      slideId: "s",
      content: {
        type: "text",
        id: "t",
        text: "本文",
        width: 300,
        height: 60,
        color: accent,
        fill: "abcdef",
        line: { color: accent, width: 2 },
      },
    },
    {
      type: "composeSlide",
      id: "free",
      layout: { type: "shape", id: "box", geometry: "rect", width: 300, height: 60, fill: accent, line: { color: accent } },
    },
  ]);
  const first = e.deck.slides[0]!.elements[0]!;
  expect(first).toMatchObject({
    text: { paragraphs: [{ inlines: [{ style: { color: accent } }], endStyle: { color: accent } }] },
    fill: { color: { kind: "rgb", value: "ABCDEF" } },
    line: { color: accent },
  });
  expect(e.deck.slides[1]!.elements[0]).toMatchObject({ fill: { color: accent }, line: { color: accent } });
  if (first.type !== "shape") throw new Error("図形がありません");
  expect(resolveColor(first.text!.paragraphs[0]!.endStyle.color, slideTheme(e.deck, e.deck.slides[0]!))).toBe("123456");
  const shaded = { ...accent, transforms: [{ kind: "shade", value: 50000 }] };
  submit([{ type: "updateContent", elementId: "t", color: shaded, fill: accent, line: { color: shaded } }]);
  const master = e.deck.masters![0]!;
  submit([
    {
      type: "upsertSlideMaster",
      master: { ...master, theme: { ...master.theme, colors: { ...master.theme!.colors, accent1: "FFFFFF" } } },
    },
  ]);
  const updated = e.deck.slides[0]!.elements[0]!;
  expect(updated).toMatchObject({
    text: { paragraphs: [{ endStyle: { color: shaded } }] },
    fill: { color: accent },
    line: { color: shaded, width: 25400 },
  });
  if (updated.type !== "shape") throw new Error("図形がありません");
  expect(resolveColor(updated.text!.paragraphs[0]!.endStyle.color, slideTheme(e.deck, e.deck.slides[0]!))).toBe("BCBCBC");
  expect(
    tools.execute("propose_edits", {
      baseVersion: e.version,
      label: "不正な色",
      edits: [{ type: "updateContent", elementId: "t", color: { kind: "theme", value: "accent99" } }],
    }).isError,
  ).toBe(true);
});

it("MCPでも未使用マスターを配下ごと削除し、承認前は文書を保持する", () => {
  const e = new Editor(createDeck());
  e.transact({ operations: addStandardMaster(e.deck, "spare") });
  const before = e.deck,
    tools = createDeckTools(e);
  const result = tools.execute("propose_edits", {
    baseVersion: e.version,
    label: "未使用原本を削除",
    edits: [{ type: "deleteSlideMaster", masterId: "spare" }],
  });
  expect(result.isError, result.content).toBe(false);
  const id = JSON.parse(result.content).proposalId;
  const preview = JSON.parse(tools.execute("read_deck", { proposalId: id, includeDesigns: true }).content);
  expect(preview.masters).toHaveLength(1);
  expect(preview.masterLayouts).toHaveLength(6);
  expect(e.deck).toEqual(before);
  expect(tools.accept(id).ok).toBe(true);
  expect(e.undo().ok).toBe(true);
  expect(e.deck).toEqual(before);
});

it("原本・枠・セクションを1つの提案で作り、未承認原本を読み、承認とUndoできる", () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  const e = new Editor(deck),
    tools = createDeckTools(e);
  const help = JSON.parse(tools.execute("get_edit_schema", { type: "upsertSlideMaster" }).content);
  help.example.master.elements = [masterPlaceholder("title", "title")];
  help.example.master.theme = {
    ...deck.theme,
    name: "専用テーマ",
    colors: { ...deck.theme.colors, accent1: "123456" },
    fonts: { major: { latin: "Arial", eastAsian: "Arial" }, minor: { latin: "Arial", eastAsian: "Arial" } },
  };
  const result = tools.execute("propose_edits", {
    baseVersion: 0,
    label: "共通デザイン",
    edits: [
      help.example,
      { type: "createMasterLayout", masterId: "master", id: "layout", name: "タイトル" },
      { type: "applyMasterLayout", slideId: "s", layoutId: "layout" },
      { type: "addSection", id: "sec", name: "本編", slideId: "s" },
    ],
  });
  expect(result.isError, result.content).toBe(false);
  const id = JSON.parse(result.content).proposalId;
  const preview = JSON.parse(tools.execute("read_deck", { proposalId: id, includeDesigns: true, includePt: true }).content);
  expect(preview.masters[0].elements[0].placeholder.kind).toBe("title");
  expect(preview.masters[0].theme.name).toBe("専用テーマ");
  expect(preview.pt.slides[0].elements[0].fontFamily).toBe("Arial");
  expect(preview.slides[0].masterLayoutId).toBe("layout");
  expect(preview.sections[0].slideIds).toEqual(["s"]);
  expect(e.deck).toEqual(deck);
  expect(tools.accept(id).ok).toBe(true);
  const read = JSON.parse(tools.execute("read_deck", {}).content);
  expect(read.designs.masters[0].theme.colors.accent1).toBe("123456");
  expect(e.deck.theme).toEqual(deck.theme);
  expect(e.undo().ok).toBe(true);
  expect(e.deck).toEqual(deck);
});

it("LLMも文書の既定で追加し、明示指定と白紙を選べる", () => {
  const e = new Editor(createEmptyDeck()),
    tools = createDeckTools(e);
  const result = tools.execute("propose_edits", {
    baseVersion: 0,
    label: "既定から追加",
    edits: [
      { type: "addStandardMaster", id: "standard" },
      { type: "setDefaultMasterLayout", layoutId: "standard.layout2" },
      { type: "addSlide", id: "default" },
      { type: "addSlide", id: "explicit", masterLayoutId: "standard.layout1" },
      { type: "addSlide", id: "blank", masterLayoutId: "standard.layout6" },
    ],
  });
  expect(result.isError, result.content).toBe(false);
  const id = JSON.parse(result.content).proposalId;
  const preview = JSON.parse(tools.execute("read_deck", { proposalId: id }).content);
  expect(preview.defaultMasterLayoutId).toBe("standard.layout2");
  expect(preview.slides.map((s: { masterLayoutId?: string }) => s.masterLayoutId)).toEqual([
    "standard.layout2",
    "standard.layout1",
    "standard.layout6",
  ]);
  expect(e.deck.slides).toEqual([]);
  expect(tools.accept(id).ok).toBe(true);
  expect(e.undo().ok).toBe(true);
  expect(e.deck).toEqual(createEmptyDeck());
});
