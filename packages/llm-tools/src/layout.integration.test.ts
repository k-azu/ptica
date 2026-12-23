import { createEmptyDeck, createSlide, Editor, OperationError, points, validateOperations } from "@ptica/extension-office/model";
import { describe, expect, it } from "vitest";
import { toolError, toolValue } from "../../../tests/fixtures/tool-results.ts";
import { createDeckTools, expandLayout, type LayoutCommand } from "./index.ts";

const text = (id: string, height?: number) => ({ type: "text" as const, id, text: "本文", ...(height === undefined ? {} : { height }) });
const command: LayoutCommand = {
  type: "composeSlide",
  id: "new",
  layout: {
    type: "rows",
    gap: 10,
    children: [
      { ...text("title"), style: "title" },
      { type: "columns", widths: [2, 1], gap: 24, children: [text("left"), text("right")] },
      text("bottom"),
    ],
  },
};

describe("ptレイアウト", () => {
  it("実測高さで縦積みし、2:1の列を整数EMUで割り当て、通常の要素にする", () => {
    const widths: number[] = [];
    const ops = expandLayout(createEmptyDeck(), command, (_body, width) => {
      widths.push(width);
      return { width, height: points(40) };
    });
    expect(validateOperations(ops)).toEqual([]);
    const op = ops[0]!;
    if (op.type !== "insertSlide") throw new Error("insertSlide");
    const [title, left, right, bottom] = op.slide.elements;
    expect(title!.frame).toMatchObject({ x: points(48), y: points(48), cy: points(40) });
    expect(left!.frame.y).toBe(points(98));
    expect(left!.frame.cx).toBe(2 * right!.frame.cx);
    expect(right!.frame.x).toBe(left!.frame.x + left!.frame.cx + points(24));
    expect(right!.frame.x + right!.frame.cx).toBe(createEmptyDeck().slideSize.cx - points(48));
    expect(bottom!.frame.y).toBe(points(148));
    expect(widths).toHaveLength(4);
    expect(title!.type === "shape" && title!.text?.paragraphs[0]?.endStyle.size).toBe(3200);
  });
  it("グリッドは行ごとの最大高さに続けて次の行を置く", () => {
    const ops = expandLayout(createEmptyDeck(), {
      type: "composeSlide",
      id: "s",
      layout: { type: "grid", columns: 2, padding: 0, gap: 10, children: [text("a", 20), text("b", 40), text("c", 30)] },
    });
    const op = ops[0]!;
    if (op.type !== "insertSlide") throw new Error("insertSlide");
    expect(op.slide.elements.map((e) => e.frame.y)).toEqual([0, 0, points(50)]);
  });
  it("絶対配置・文字列・空段落の書式・画像の縦横比を解決する", () => {
    const deck = createEmptyDeck();
    deck.assets.push({ id: "photo", kind: "image", mimeType: "image/png", uri: "asset:photo", pixelWidth: 800, pixelHeight: 400 });
    const ops = expandLayout(deck, {
      type: "composeSlide",
      id: "s",
      layout: {
        type: "absolute",
        padding: 0,
        children: [
          { ...text("a", 50), text: "見出し\r\n", x: 10.25, y: 20, width: 200, fontFamily: "メイリオ", fontSize: 24, color: "abc123" },
          { type: "image", id: "img", assetId: "photo", x: 300, width: 200 },
          { type: "shape", id: "rect", geometry: "rect", width: 20, height: 10, fill: "FF0000" },
        ],
      },
    });
    const op = ops[0]!;
    if (op.type !== "insertSlide") throw new Error("insertSlide");
    expect(op.slide.elements[0]!.frame.x).toBe(points(10.25));
    const a = op.slide.elements[0]!;
    expect(a.type === "shape" && a.text?.paragraphs[1]?.endStyle).toMatchObject({
      size: 2400,
      fonts: { eastAsian: { kind: "name", value: "メイリオ" } },
      color: { value: "ABC123" },
    });
    expect(op.slide.elements[1]!.frame.cy).toBe(points(100));
    expect(validateOperations(ops)).toEqual([]);
  });
  it("固定高さなし・計測なしの作成を推測値で成功させない", () => {
    expect(() => expandLayout(createEmptyDeck(), command)).toThrow(/text measurement/);
    expect(() => expandLayout(createEmptyDeck(), command, () => ({ width: 1, height: NaN }))).toThrow(/Invalid text measurement/);
  });
  it.each([
    { type: "columns", widths: [1], children: [text("a", 1), text("b", 1)] },
    { type: "rows", padding: 1000, children: [text("a", 1)] },
    { type: "rows", children: [{ ...text("a", 1), x: 1 }] },
    { type: "absolute", children: [text("a", 1)] },
    { type: "rows", children: [{ type: "shape", id: "a", geometry: "rect" }] },
  ] as const)("不正な配置制約を診断にする: %j", (layout) => {
    const tools = createDeckTools(new Editor(createEmptyDeck()));
    const result = tools.execute("edit_deck", { baseVersion: 0, title: "bad", edits: [{ type: "composeSlide", id: "s", layout }] });
    expect(result.isError, result.content).toBe(true);
    expect(tools.changes.list()).toHaveLength(0);
  });
});

it("measures with a theme that an earlier edit of the same call sets, and one undo takes the whole call back", () => {
  const editor = new Editor(createEmptyDeck());
  const before = editor.deck;
  const tools = createDeckTools(editor, {
    measureText: (deck, _body, width) => {
      expect(deck.theme.name).toBe("changed");
      return { width, height: points(40) };
    },
  });
  const result = tools.execute("edit_deck", {
    baseVersion: 0,
    title: "layout",
    edits: [{ type: "setDeckProps", props: { theme: { ...editor.deck.theme, name: "changed" } } }, command],
  });
  expect(result.isError, result.content).toBe(false);
  expect(editor.deck.slides).toHaveLength(1);
  editor.undo();
  expect(editor.deck).toEqual(before);
});

it("merges with a change that commits while the host lays the edits out", async () => {
  const editor = new Editor(createEmptyDeck());
  const tools = createDeckTools(editor);
  const result = await tools.executeAsync(
    "edit_deck",
    { baseVersion: 0, title: "layout", edits: [command] },
    {
      layout: async (deck, edit) => {
        editor.transact({ operations: [{ type: "insertSlide", index: 0, slide: createSlide("user") }], origin: "user" });
        return expandLayout(deck, edit, () => ({ width: 1, height: 1 }));
      },
    },
  );
  expect(toolValue(result)).toMatchObject({ version: 2, addedSlides: [{ slideId: "new" }] });
  expect(editor.deck.slides.map((slide) => slide.id)).toEqual(["user", "new"]);
});

it("reports a measurement that the host refuses as a refused edit, and throws any other failure of the host", async () => {
  const editor = new Editor(createEmptyDeck());
  const tools = createDeckTools(editor);
  const edits = [{ type: "addSlide", id: "first" }, command];
  const refused = await tools.executeAsync(
    "edit_deck",
    { baseVersion: 0, title: "layout", edits },
    {
      layout: async () => {
        throw new OperationError("invalid-layout", "The view cannot lay out this command.");
      },
    },
  );
  expect(refused.isError).toBe(true);
  expect(toolError(refused)).toMatchObject({ code: "invalid-layout", index: 1 });
  const broken = tools.executeAsync(
    "edit_deck",
    { baseVersion: 0, title: "layout", edits },
    {
      layout: async () => {
        throw new Error("The view closed.");
      },
    },
  );
  await expect(broken).rejects.toThrow("The view closed.");
  expect(tools.changes.list()).toHaveLength(0);
  // Without a measuring host, the same edits run synchronously.
  expect(tools.execute("edit_deck", { baseVersion: 0, title: "plain", edits: [edits[0]] }).isError).toBe(false);
});

it("moves what follows a text that an edit in points made longer", () => {
  const editor = new Editor(createEmptyDeck());
  const tools = createDeckTools(editor, { measureText: (_deck, body, width) => ({ width, height: points(body.paragraphs.length * 20) }) });
  const first = tools.execute("edit_deck", { baseVersion: 0, title: "配置", edits: [command] });
  expect(first.isError, first.content).toBe(false);
  const initial = toolValue(tools.execute("read_deck", { includeModel: true, slideId: "new" }));
  expect(initial.slide.layout.type).toBe("rows");
  const revised = tools.execute("edit_deck", {
    baseVersion: editor.version,
    title: "追記",
    edits: [
      {
        type: "updateContent",
        elementId: "left",
        text: "本文\n追加1\n追加2\n追加3\n追加4",
        fontSize: 20,
        color: "aabbcc",
        align: "center",
      },
    ],
  });
  expect(revised.isError, revised.content).toBe(false);
  const edited = toolValue(tools.execute("read_deck", { includeModel: true, slideId: "new" }));
  const [title, left, right, footer] = edited.slide.elements;
  expect(title).toEqual(initial.slide.elements[0]);
  expect(right).toEqual(initial.slide.elements[2]);
  expect(left.text.paragraphs).toHaveLength(5);
  expect(
    left.text.paragraphs.every(
      (p: { endStyle: { size: number; color: unknown }; align: string }) =>
        p.endStyle.size === 2000 &&
        p.align === "center" &&
        JSON.stringify(p.endStyle.color) === JSON.stringify({ kind: "rgb", value: "AABBCC" }),
    ),
  ).toBe(true);
  expect(footer.frame.y).toBe(left.frame.y + left.frame.cy + points(10));
  expect(footer.frame.y).toBeGreaterThan(initial.slide.elements[3].frame.y);
});

it("updateContentの寸法はptで制約へ反映し、座標指定は手動配置へ切り替える", () => {
  const editor = new Editor(createEmptyDeck());
  const tools = createDeckTools(editor, { measureText: (_d, _b, width) => ({ width, height: points(20) }) });
  const proposed = tools.execute("edit_deck", {
    baseVersion: 0,
    title: "配置",
    edits: [command, { type: "updateContent", elementId: "left", width: 200, height: 100 }, { type: "reflowSlide", slideId: "new" }],
  });
  expect(proposed.isError, proposed.content).toBe(false);
  expect(editor.deck.slides[0]!.elements[1]!.frame).toMatchObject({ cx: points(200), cy: points(100) });
  const rotated = tools.execute("edit_deck", {
    baseVersion: editor.version,
    title: "回転",
    edits: [
      { type: "updateContent", elementId: "left", rotation: 30 },
      { type: "reflowSlide", slideId: "new" },
    ],
  });
  expect(rotated.isError, rotated.content).toBe(false);
  const rotatedSlide = editor.deck.slides[0]!;
  expect(rotatedSlide.elements[1]!.frame).toMatchObject({ rot: 1800000 });
  const moved = tools.execute("edit_deck", {
    baseVersion: editor.version,
    title: "移動",
    edits: [{ type: "updateContent", elementId: "left", x: 10, y: 20 }],
  });
  expect(moved.isError, moved.content).toBe(false);
  expect(editor.deck.slides[0]!.elements[1]!.frame).toMatchObject({ x: points(10), y: points(20) });
  expect(JSON.stringify(editor.deck.slides[0]!.layout)).not.toContain('"elementId":"left"');
});

it("計測付きSDKでは削除後も残りの行を再配置する", () => {
  const editor = new Editor(createEmptyDeck());
  const tools = createDeckTools(editor, { measureText: (_d, _b, width) => ({ width, height: points(20) }) });
  tools.execute("edit_deck", { baseVersion: 0, title: "配置", edits: [command] });
  const old = editor.deck.slides[0]!.elements.at(-1)!.frame.y;
  const removed = tools.execute("edit_deck", {
    baseVersion: editor.version,
    title: "削除",
    edits: [{ type: "deleteElement", elementId: "title" }],
  });
  expect(removed.isError, removed.content).toBe(false);
  expect(editor.deck.slides[0]!.elements.at(-1)!.frame.y).toBe(old - points(30));
});

it("画像の手動トリミングを再配置で上書きせず、Undoで制約も復元する", () => {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "photo", kind: "image", mimeType: "image/png", uri: "asset:photo", pixelWidth: 800, pixelHeight: 400 });
  const editor = new Editor(deck);
  const ops = expandLayout(deck, {
    type: "composeSlide",
    id: "image-slide",
    layout: { type: "rows", children: [{ type: "image", id: "image", assetId: "photo", height: 100, mode: "cover" }] },
  });
  expect(editor.transact({ operations: ops }).ok).toBe(true);
  const before = editor.deck;
  const image = before.slides[0]!.elements[0]!;
  if (image.type !== "image") throw new Error("画像が必要です");
  expect(
    editor.transact({
      operations: [{ type: "setElementProps", elementId: "image", props: { crop: { ...image.crop, left: image.crop.left + 1000 } } }],
    }).ok,
  ).toBe(true);
  expect(editor.deck.slides[0]).not.toHaveProperty("layout");
  editor.undo();
  expect(editor.deck).toEqual(before);
});
