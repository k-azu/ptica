import { createEmptyDeck, Editor, points, type ShapeElement, type TextBody } from "@ptica/extension-office/model";
import { describe, expect, it } from "vitest";
import { toolValue } from "../../../tests/fixtures/tool-results.ts";
import { createDeckTools } from "./index.ts";

// フォントサイズと本文量への追従を、DOMに依存しない計測で確かめる。
const measure = (_deck: unknown, body: TextBody, width: number) => {
  const size = body.paragraphs[0]!.endStyle.size / 100;
  return { width: body.wrap ? width : points(size * 4), height: points(size * 1.2 * body.paragraphs.length) };
};
function setup() {
  const editor = new Editor(createEmptyDeck());
  const tools = createDeckTools(editor, { measureText: measure });
  const propose = (edits: unknown[], proposalId?: string) => {
    const result = tools.execute("propose_edits", {
      baseVersion: editor.version,
      label: "評価の再現",
      edits,
      ...(proposalId ? { proposalId } : {}),
    });
    expect(result.isError, result.content).toBe(false);
    return toolValue(result).proposalId as string;
  };
  const read = (proposalId?: string) => {
    const result = tools.execute("read_deck", { slideId: "s", includePt: true, includeModel: true, ...(proposalId ? { proposalId } : {}) });
    expect(result.isError, result.content).toBe(false);
    return toolValue(result);
  };
  return { editor, tools, propose, read };
}
const add = (id: string, extra = {}) => ({
  type: "addContent",
  slideId: "s",
  content: { type: "text", id, text: "ページ番号", width: 100, fontSize: 14, ...extra },
});
const compose = {
  type: "composeSlide",
  id: "s",
  layout: {
    type: "rows",
    gap: 10,
    padding: 20,
    children: [
      {
        type: "columns",
        widths: [2, 1],
        gap: 12,
        children: [
          { type: "text", id: "a", text: "本文", fontSize: 20 },
          { type: "text", id: "b", text: "補足", fontSize: 20 },
        ],
      },
      { type: "text", id: "footer", text: "フッター", fontSize: 14 },
    ],
  },
};

it("高さ省略の自由配置テキストは14ptから16ptへの編集後も自動高さを保ち、承認・Undoできる", () => {
  const { editor, tools, propose, read } = setup();
  const before = editor.deck;
  const first = propose([{ type: "addSlide", id: "s" }, add("page")]);
  expect(read(first).slide.elements[0].text.autofit.kind).toBe("resizeShape");
  const revised = propose([{ type: "updateContent", elementId: "page", fontSize: 16 }], first);
  const result = read(revised),
    el = result.slide.elements[0];
  expect(el.frame).toMatchObject({ cx: points(100), cy: points(19.2) });
  expect(result.pt.slides[0].elements[0]).toMatchObject({
    elementId: "page",
    width: 100,
    height: 19.2,
    fontSize: 16,
    autofit: "resizeShape",
  });
  // 既定値（wrap=true）は要約から省く。
  expect(result.pt.slides[0].elements[0]).not.toHaveProperty("wrap");
  expect(editor.deck).toBe(before);
  expect(tools.accept(revised).ok).toBe(true);
  expect(read().slide).toEqual(result.slide);
  editor.undo();
  expect(editor.deck).toEqual(before);
  editor.redo();
  expect(read().slide).toEqual(result.slide);
});

it("固定高さ・自動調整なしは維持し、折り返しOFFの自動調整は幅と高さへ追従する", () => {
  const { propose, read } = setup();
  const id = propose([
    { type: "addSlide", id: "s" },
    add("fixed", { height: 40 }),
    add("none", { autofit: "none" }),
    add("natural", { wrap: false }),
    ...["fixed", "none", "natural"].map((elementId) => ({ type: "updateContent", elementId, fontSize: 16 })),
  ]);
  const [fixed, none, natural] = read(id).slide.elements;
  expect(fixed.frame.cy).toBe(points(40));
  expect(none.frame.cy).toBe(points(16.8));
  expect(natural.frame).toMatchObject({ cx: points(64), cy: points(19.2) });
});

it("縮小は元の文字サイズを保持し、短くすると元の倍率に戻る", () => {
  const { propose, read } = setup();
  const first = propose([{ type: "addSlide", id: "s" }, add("page", { height: 20, text: "1\n2\n3", autofit: "shrinkText" })]);
  const before = read(first).slide.elements[0];
  expect(before.text.autofit.fontScale).toBeLessThan(100000);
  expect(before.text.paragraphs[0].endStyle.size).toBe(1400);
  const second = propose([{ type: "updateContent", elementId: "page", text: "1" }], first);
  expect(read(second).slide.elements[0].text.autofit.fontScale).toBe(100000);
  expect(read(second).slide.elements[0].frame).toEqual(before.frame);
});

it("塗り・線・段落余白を作成と同じ単位で編集し、省略した線端を保持する", () => {
  const { propose, read } = setup();
  const first = propose([
    { type: "addSlide", id: "s" },
    add("page", { fill: "aabbcc", line: { color: "123456", width: 1.5 }, spaceBefore: 3, spaceAfter: 8, lineSpacing: 24 }),
  ]);
  const original: ShapeElement = read(first).slide.elements[0];
  expect(original.fill).toMatchObject({ color: { value: "AABBCC" } });
  expect(original.text!.paragraphs[0]).toMatchObject({
    lineSpacing: { kind: "points", value: 2400 },
    spaceBefore: { kind: "points", value: 300 },
  });
  if (original.line.kind !== "solid") throw new Error("Line not found.");
  const second = propose(
    [
      {
        type: "setElementProps",
        elementId: "page",
        props: { line: { ...original.line, tailEnd: { type: "arrow", width: "lg", length: "sm" } } },
      },
      {
        type: "updateContent",
        elementId: "page",
        fill: null,
        line: { width: 2.25, dash: "dash" },
        lineSpacing: 26,
        spaceBefore: 0,
        spaceAfter: 4,
      },
    ],
    first,
  );
  const result = read(second),
    el = result.slide.elements[0];
  expect(el.fill).toEqual({ kind: "none" });
  expect(el.line).toMatchObject({
    width: points(2.25),
    color: { value: "123456" },
    dash: "dash",
    tailEnd: { type: "arrow", width: "lg", length: "sm" },
  });
  expect(result.pt.slides[0].elements[0]).toMatchObject({ lineSpacing: 26, spaceAfter: 4, line: { width: 2.25 } });
  // 既定値（段落前の間隔0・塗りなし）は要約から省く。
  expect(result.pt.slides[0].elements[0]).not.toHaveProperty("spaceBefore");
  expect(result.pt.slides[0].elements[0]).not.toHaveProperty("fill");
  const third = propose([{ type: "updateContent", elementId: "page", line: null, wrap: false, autofit: "none" }], second);
  expect(read(third).slide.elements[0]).toMatchObject({ line: { kind: "none" }, text: { wrap: false, autofit: { kind: "none" } } });
});

it("入れ子のコンテナーをptで編集し、既存要素を挿入、削除時は内容と現在位置を残す", () => {
  const { editor, tools, propose, read } = setup();
  const first = propose([compose]);
  const initial = read(first);
  const next = propose(
    [
      { type: "updateLayout", slideId: "s", path: [0], gap: 32, padding: 8, widths: [1, 2] },
      add("extra"),
      { type: "updateLayout", slideId: "s", insert: { index: 1, node: { type: "element", elementId: "extra" } } },
    ],
    first,
  );
  const result = read(next),
    [a, b] = result.slide.elements;
  expect(a.frame.cx * 2).toBeCloseTo(b.frame.cx, -1);
  expect(b.frame.x - a.frame.x - a.frame.cx).toBe(points(32));
  expect(a.frame.x).toBe(points(28));
  expect(result.pt.slides[0].layout.children[0]).toMatchObject({ path: [0], gap: 32, padding: 8, widths: [1, 2] });
  expect(result.slide.elements.find((e: { id: string }) => e.id === "footer").frame.y).toBeGreaterThan(initial.slide.elements[2].frame.y);
  const detached = propose([{ type: "updateLayout", slideId: "s", path: [0], remove: [0] }], next);
  const removed = read(detached);
  expect(removed.slide.elements[0]).toEqual(a);
  expect(removed.slide.layout.children[0].widths).toEqual([2]);
  expect(tools.accept(detached).ok).toBe(true);
  editor.undo();
  expect(editor.deck.slides).toEqual([]);
  editor.redo();
  expect(read().slide).toEqual(removed.slide);
});

it("グリッドの列数変更と参照コンテナーの挿入、空コンテナーの除去に対応する", () => {
  const { propose, read } = setup();
  const first = propose([
    compose,
    add("extra"),
    {
      type: "updateLayout",
      slideId: "s",
      remove: [0],
      insert: {
        index: 0,
        node: {
          type: "grid",
          columns: 2,
          gap: 8,
          children: [
            { type: "element", elementId: "a" },
            { type: "element", elementId: "b" },
            { type: "element", elementId: "extra" },
          ],
        },
      },
    },
  ]);
  const next = propose([{ type: "updateLayout", slideId: "s", path: [0], columns: 1 }], first);
  const elements = read(next).slide.elements;
  expect(elements[1].frame.y).toBe(elements[0].frame.y + elements[0].frame.cy + points(8));
  const empty = propose(
    [
      { type: "updateLayout", slideId: "s", path: [0], remove: [0, 1, 2] },
      { type: "updateLayout", slideId: "s", remove: [0] },
    ],
    next,
  );
  expect(read(empty).slide.layout).toBeUndefined();
  expect(read(empty).slide.elements).toHaveLength(4);
});

describe("不正なコンテナー編集は既存の未承認提案を保持する", () => {
  it.each([
    { path: [5], gap: 12 },
    { path: [0, 0], gap: 12 },
    { remove: [5] },
    { insert: { index: 10, node: { type: "element", elementId: "a" } } },
    { insert: { index: 1, node: { type: "element", elementId: "missing" } } },
    { insert: { index: 1, node: { type: "element", elementId: "a" } } },
    { path: [0], widths: [1] },
    { columns: 2 },
    { x: 10 },
  ])("%j", (edit) => {
    const { editor, tools, propose, read } = setup();
    const id = propose([compose]),
      original = read(id);
    const result = tools.execute("propose_edits", {
      baseVersion: editor.version,
      proposalId: id,
      label: "不正な編集",
      edits: [{ type: "updateLayout", slideId: "s", ...edit }],
    });
    expect(result.isError, result.content).toBe(true);
    expect(read(id)).toEqual(original);
    expect(tools.pending()).toHaveLength(1);
    expect(editor.deck.slides).toEqual([]);
  });
});

it("pt併記は正本を変えず、混在した文字サイズを単一値として返さない", () => {
  const { tools, propose, read } = setup();
  const id = propose([
    { type: "addSlide", id: "s" },
    add("page", { width: 100.1234, fontFamily: "Meiryo UI" }),
    { type: "setTextStyle", target: { elementId: "page", from: 0, to: 1 }, style: { fontSize: 20 } },
  ]);
  const result = read(id),
    view = result.pt.slides[0].elements[0];
  expect(view.fontSize).toBeUndefined();
  expect(view.fontFamily).toBe("Meiryo UI");
  expect(points(view.width)).toBe(result.slide.elements[0].frame.cx);
  expect(toolValue(tools.execute("read_deck", { includeModel: true, proposalId: id, slideId: "s" }))).toEqual({
    version: 0,
    proposalId: id,
    status: "pending",
    slide: result.slide,
    theme: expect.objectContaining({ id: "document" }),
  });
  expect(toolValue(tools.execute("read_deck", { includePt: true })).pt.slides).toEqual([]);
  expect(toolValue(tools.execute("read_deck", { proposalId: id, includePt: true })).pt.slides[0]).toEqual(result.pt.slides[0]);
});

it("先行した本文編集の再配置を確定してから参照を外し、未計測の高さに戻さない", () => {
  const { propose, read } = setup();
  const id = propose([
    compose,
    { type: "updateContent", elementId: "a", text: "1\n2\n3\n4" },
    { type: "updateLayout", slideId: "s", remove: [0] },
  ]);
  const slide = read(id).slide;
  expect(slide.elements[0].frame.cy).toBe(points(96));
  expect(slide.elements[2].frame.y).toBe(points(20));
  expect(slide.layout.children.map((n: { elementId: string }) => n.elementId)).toEqual(["footer"]);
});

it("ptビューは表とグループを含む文書も読み取り、参照にできない対象を拒否する", () => {
  const { propose, tools, read } = setup();
  const id = propose([
    compose,
    {
      type: "addTable",
      slideId: "s",
      id: "table",
      rows: 2,
      columns: 2,
      rect: { x: 0, y: 0, width: 100, height: 100 },
    },
    add("c"),
    add("d"),
    { type: "groupElements", elementIds: ["c", "d"], id: "group" },
    { type: "addSlide", id: "other" },
    { ...add("other-text"), slideId: "other" },
  ]);
  const view = read(id).pt.slides[0];
  expect(view.elements.find((e: { elementId: string }) => e.elementId === "table")).toMatchObject({
    type: "table",
    width: 100,
    height: 100,
  });
  expect(view.elements.find((e: { elementId: string }) => e.elementId === "group").children).toHaveLength(2);
  for (const elementId of ["table", "group", "c", "other-text"]) {
    const result = tools.execute("propose_edits", {
      baseVersion: 0,
      proposalId: id,
      label: "不正な参照",
      edits: [{ type: "updateLayout", slideId: "s", insert: { index: 0, node: { type: "element", elementId } } }],
    });
    expect(result.isError, result.content).toBe(true);
  }
});

it("文字の上下揃えと内側余白をptで読み書きし、部分更新で他の辺と文字書式を保持する", () => {
  const { editor, tools, propose, read } = setup();
  const before = editor.deck;
  const first = propose([
    { type: "addSlide", id: "s" },
    add("title", {
      text: "見出し",
      x: 70,
      y: 30,
      width: 400,
      height: 60,
      verticalAlign: "middle",
      insets: { top: 4, right: 8, bottom: 6, left: 10 },
    }),
  ]);
  expect(read(first).pt.slides[0].elements[0]).toMatchObject({
    verticalAlign: "middle",
    insets: { top: 4, right: 8, bottom: 6, left: 10 },
  });
  const firstFrame = read(first).slide.elements[0].frame;
  const next = propose(
    [
      { type: "updateContent", elementId: "title", verticalAlign: "bottom", insets: { top: 0 } },
      { type: "updateContent", elementId: "title", text: "修正した見出し" },
    ],
    first,
  );
  const result = read(next);
  expect(result.pt.slides[0].elements[0]).toMatchObject({
    verticalAlign: "bottom",
    insets: { top: 0, right: 8, bottom: 6, left: 10 },
    fontSize: 14,
  });
  expect(result.slide.elements[0].frame).toEqual(firstFrame);
  expect(tools.accept(next).ok).toBe(true);
  editor.undo();
  expect(editor.deck).toEqual(before);
  editor.redo();
  expect(read().slide).toEqual(result.slide);
});
