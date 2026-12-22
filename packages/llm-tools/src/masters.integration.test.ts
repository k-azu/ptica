import { resolveColor } from "@ptica/core/engine";
import {
  addStandardMaster,
  createDeck,
  createEmptyDeck,
  createSlide,
  Editor,
  masterPlaceholder,
  slideTheme,
} from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { toolValue } from "../../../tests/fixtures/tool-results.ts";
import { createDeckTools } from "./index.ts";

it("簡易IFでマスターのテーマ色を参照し、作成・部分編集・配色変更でも参照を保持する", () => {
  const deck = createDeck();
  deck.masters![0]!.theme!.colors.accent1 = "123456";
  const e = new Editor(deck),
    tools = createDeckTools(e);
  const accent = { kind: "theme", value: "accent1" };
  const submit = (edits: unknown[]) => {
    const result = tools.execute("edit_deck", { baseVersion: e.version, title: "配色", edits });
    expect(result.isError, result.content).toBe(false);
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
    tools.execute("edit_deck", {
      baseVersion: e.version,
      title: "不正な色",
      edits: [{ type: "updateContent", elementId: "t", color: { kind: "theme", value: "accent99" } }],
    }).isError,
  ).toBe(true);
});

it("deletes an unused master with its layouts, and one undo brings them back", () => {
  const e = new Editor(createDeck());
  e.transact({ operations: addStandardMaster(e.deck, "spare") });
  const before = e.deck,
    tools = createDeckTools(e);
  const result = tools.execute("edit_deck", {
    baseVersion: e.version,
    title: "未使用原本を削除",
    edits: [{ type: "deleteSlideMaster", masterId: "spare" }],
  });
  expect(result.isError, result.content).toBe(false);
  const preview = toolValue(tools.execute("read_deck", { includeDesigns: true }));
  expect(preview.masters).toHaveLength(1);
  expect(preview.masterLayouts).toHaveLength(6);
  expect(e.undo()?.ok).toBe(true);
  expect(e.deck).toEqual(before);
});

it("creates a master, a layout and a section in one call, reads them back, and one undo removes them", () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  const e = new Editor(deck),
    tools = createDeckTools(e);
  const help = toolValue(tools.execute("get_edit_schema", { type: "upsertSlideMaster" }));
  help.example.master.elements = [masterPlaceholder("title", "title")];
  help.example.master.theme = {
    ...deck.theme,
    name: "専用テーマ",
    colors: { ...deck.theme.colors, accent1: "123456" },
    fonts: { major: { latin: "Arial", eastAsian: "Arial" }, minor: { latin: "Arial", eastAsian: "Arial" } },
  };
  const result = tools.execute("edit_deck", {
    baseVersion: 0,
    title: "共通デザイン",
    edits: [
      help.example,
      { type: "createMasterLayout", masterId: "master", id: "layout", name: "タイトル" },
      { type: "applyMasterLayout", slideId: "s", layoutId: "layout" },
      { type: "addSection", id: "sec", name: "本編", slideId: "s" },
    ],
  });
  expect(result.isError, result.content).toBe(false);
  const preview = toolValue(tools.execute("read_deck", { includeDesigns: true, includePt: true }));
  expect(preview.masters[0].elements[0].placeholder.kind).toBe("title");
  expect(preview.masters[0].theme.name).toBe("専用テーマ");
  expect(preview.pt.slides[0].elements[0].fontFamily).toBe("Arial");
  expect(preview.slides[0].masterLayoutId).toBe("layout");
  expect(preview.sections[0].slideIds).toEqual(["s"]);
  const read = toolValue(tools.execute("read_deck", {}));
  expect(read.designs.masters[0].theme.colors.accent1).toBe("123456");
  expect(e.deck.theme).toEqual(deck.theme);
  expect(e.undo()?.ok).toBe(true);
  expect(e.deck).toEqual(deck);
});

it("adds slides with the default layout of the document, a named one and a blank one", () => {
  const e = new Editor(createEmptyDeck()),
    tools = createDeckTools(e);
  const result = tools.execute("edit_deck", {
    baseVersion: 0,
    title: "既定から追加",
    edits: [
      { type: "addStandardMaster", id: "standard" },
      { type: "setDefaultMasterLayout", layoutId: "standard.layout2" },
      { type: "addSlide", id: "default" },
      { type: "addSlide", id: "explicit", masterLayoutId: "standard.layout1" },
      { type: "addSlide", id: "blank", masterLayoutId: "standard.layout6" },
    ],
  });
  expect(result.isError, result.content).toBe(false);
  const preview = toolValue(tools.execute("read_deck", {}));
  expect(preview.defaultMasterLayoutId).toBe("standard.layout2");
  expect(preview.slides.map((s: { masterLayoutId?: string }) => s.masterLayoutId)).toEqual([
    "standard.layout2",
    "standard.layout1",
    "standard.layout6",
  ]);
  expect(e.undo()?.ok).toBe(true);
  expect(e.deck).toEqual(createEmptyDeck());
});

it("keeps the template title and reflows two sections inside the chosen body frame", () => {
  const deck = createDeck(),
    source = deck.masterLayouts![0]!;
  const slot = source.elements.find((e) => e.placeholder?.kind === "body")!;
  Object.assign(slot.frame, { x: 1000000, y: 2000000, cx: 5000000, cy: 1500000 });
  const editor = new Editor(deck);
  const tools = createDeckTools(editor);
  const add = { type: "addSlide", id: "brief", masterLayoutId: source.id, placeholders: { title: "Briefing" } };
  const layout = { type: "columns", gap: 10, children: ["left", "right"].map((id) => ({ type: "text", id, text: id, height: 45 })) };
  const compose = { type: "composeSlide", slideId: "brief", withinPlaceholder: "body", layout };
  const result = tools.execute("edit_deck", { baseVersion: 0, title: "Briefing", edits: [add, compose] });
  expect(result.isError, result.content).toBe(false);
  expect(toolValue(result).addedSlides).toEqual([{ slideId: "brief", masterLayoutId: source.id }]);
  const slide = editor.deck.slides[0]!;
  const title = slide.elements.find((e) => e.placeholder?.kind === "title")!;
  expect(slide.masterLayoutId).toBe(source.id);
  expect(title.placeholder?.sourceId).toBe(source.elements.find((e) => e.placeholder?.kind === "title")!.id);
  const [left, right] = slide.elements.slice(-2);
  expect(left!.frame).toMatchObject({ x: slot.frame.x, y: slot.frame.y, cx: (slot.frame.cx - 127000) / 2 });
  expect(right!.frame.x + right!.frame.cx).toBe(slot.frame.x + slot.frame.cx);
  const revision = tools.execute("edit_deck", {
    baseVersion: toolValue(result).version,
    changeId: toolValue(result).changeId,
    title: "Gutter",
    edits: [{ type: "updateLayout", slideId: "brief", path: [0], gap: 20 }],
  });
  expect(revision.isError, revision.content).toBe(false);
  expect(toolValue(revision).addedSlides).toBeUndefined();
  const next = editor.deck.slides[0]!;
  expect(next.elements.find((e) => e.id === title.id)).toEqual(title);
  expect(next.elements.at(-1)!.frame.cx).toBe((slot.frame.cx - 254000) / 2);
  expect(toolValue(revision).changes.elements).not.toContain(title.id);
  expect(deck.slides).toHaveLength(0);
});

it("preserves filled or ambiguous template slots and explains paragraph versus repeated-slot input", () => {
  const editor = new Editor(createDeck());
  const tools = createDeckTools(editor);
  const editDeck = (id: string, body: string | string[], withinPlaceholder?: string) =>
    tools.execute("edit_deck", {
      baseVersion: editor.version,
      title: "Template",
      edits: [
        { type: "addSlide", masterLayoutId: id, id: "s", placeholders: { body } },
        ...(withinPlaceholder
          ? [
              {
                type: "composeSlide",
                slideId: "s",
                withinPlaceholder,
                layout: { type: "rows", children: [{ type: "text", id: "item", text: "hello", height: 30 }] },
              },
            ]
          : []),
      ],
    });
  const single = "standard.layout1",
    double = "standard.layout2";
  expect(editDeck(single, ["a", "b"]).content).toContain("newline separators");
  expect(editDeck(single, "already filled", "body").isError).toBe(true);
  expect(editDeck(double, [], "body").isError).toBe(true);
  expect(tools.changes.list()).toHaveLength(0);
  const bodies = [
    ["a\nb", single],
    [["a", "b"], double],
  ].map(([body, layout]) => {
    expect(editDeck(layout as string, body!).isError).toBe(false);
    const slide = editor.deck.slides[0]!;
    editor.undo();
    return slide.elements
      .filter((e) => e.placeholder?.kind === "body")
      .map((e) => e.type === "shape" && e.text?.paragraphs.map((p) => p.inlines.map((i) => (i.type === "text" ? i.text : "")).join("")));
  });
  expect(bodies).toEqual([[["a", "b"]], [["a"], ["b"]]]);
});
