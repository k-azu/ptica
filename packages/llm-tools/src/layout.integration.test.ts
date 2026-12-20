import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  Editor,
  OperationError,
  points,
  validateOperations,
} from "@ptica/extension-office/model";
import { describe, expect, it } from "vitest";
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
    const result = tools.execute("propose_edits", { baseVersion: 0, label: "bad", edits: [{ type: "composeSlide", id: "s", layout }] });
    expect(result.isError, result.content).toBe(true);
    expect(tools.pending()).toHaveLength(0);
  });
});

it("同一提案のテーマ変更を計測に渡し、承認前は不変、承認後は一度のUndoで戻せる", () => {
  const editor = new Editor(createEmptyDeck());
  const before = editor.deck;
  const tools = createDeckTools(editor, {
    measureText: (deck, _body, width) => {
      expect(deck.theme.name).toBe("changed");
      return { width, height: points(40) };
    },
  });
  const result = tools.execute("propose_edits", {
    baseVersion: 0,
    label: "layout",
    edits: [{ type: "setDeckProps", props: { theme: { ...editor.deck.theme, name: "changed" } } }, command],
  });
  expect(result.isError, result.content).toBe(false);
  expect(editor.deck).toBe(before);
  expect(tools.accept(JSON.parse(result.content).proposalId).ok).toBe(true);
  expect(editor.deck.slides).toHaveLength(1);
  editor.undo();
  expect(editor.deck).toEqual(before);
});

it("非同期計測中に版が変わったら提案を登録しない", async () => {
  const editor = new Editor(createEmptyDeck());
  const tools = createDeckTools(editor);
  const result = await tools.executeAsync("propose_edits", { baseVersion: 0, label: "layout", edits: [command] }, async (deck, edit) => {
    editor.transact({ operations: [{ type: "insertSlide", index: 0, slide: createSlide("user") }], origin: "user" });
    return expandLayout(deck, edit, () => ({ width: 1, height: 1 }));
  });
  expect(result.isError).toBe(true);
  expect(result.content).toContain("during measurement");
  expect(tools.pending()).toHaveLength(0);
});

it("reports a measurement that the host refuses as a refused edit, and throws any other failure of the host", async () => {
  const editor = new Editor(createEmptyDeck());
  const tools = createDeckTools(editor);
  const edits = [{ type: "addSlide", id: "first" }, command];
  const refused = await tools.executeAsync("propose_edits", { baseVersion: 0, label: "layout", edits }, async () => {
    throw new OperationError("invalid-layout", "The view cannot lay out this command.");
  });
  expect(refused.isError).toBe(true);
  expect(JSON.parse(refused.content)).toMatchObject({ code: "invalid-layout", index: 1 });
  const broken = tools.executeAsync("propose_edits", { baseVersion: 0, label: "layout", edits }, async () => {
    throw new Error("The view closed.");
  });
  await expect(broken).rejects.toThrow("The view closed.");
  expect(tools.pending()).toHaveLength(0);
  // Without a measuring host, the same edits run synchronously.
  expect(tools.execute("propose_edits", { baseVersion: 0, label: "plain", edits: [edits[0]] }).isError).toBe(false);
});

it("未承認の提案を部分修正し、失敗では元の提案を残し、古い提案の修正を拒否する", () => {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [createTextBox("body", createFrame(0, 0, 100, 100), createTextBody([createParagraph([createTextRun("元")])]))]),
  );
  const editor = new Editor(deck),
    tools = createDeckTools(editor);
  const first = JSON.parse(
    tools.execute("propose_edits", { baseVersion: 0, label: "first", edits: [{ type: "setPlainText", elementId: "body", text: "提案" }] })
      .content,
  );
  const bad = tools.execute("propose_edits", {
    baseVersion: 0,
    proposalId: first.proposalId,
    label: "bad",
    edits: [{ type: "deleteElement", elementId: "missing" }],
  });
  expect(bad.isError).toBe(true);
  expect(tools.pending()[0]!.id).toBe(first.proposalId);
  const result = tools.execute("propose_edits", {
    baseVersion: 0,
    proposalId: first.proposalId,
    label: "revision",
    edits: [{ type: "setPlainText", elementId: "body", text: "修正版" }],
  });
  expect(result.isError, result.content).toBe(false);
  expect(editor.deck).toEqual(deck);
  expect(tools.pending()).toHaveLength(1);
  expect(tools.accept(first.proposalId).ok).toBe(false);
  const revised = JSON.parse(result.content).proposalId;
  expect(tools.accept(revised).ok).toBe(true);
  editor.undo();
  expect(editor.deck).toEqual(deck);
  expect(
    tools.execute("propose_edits", {
      baseVersion: editor.version,
      proposalId: revised,
      label: "stale",
      edits: [{ type: "deleteSlide", slideId: "s" }],
    }).isError,
  ).toBe(true);
});

it("部分修正の非同期計測中に破棄された提案を復活させない", async () => {
  const editor = new Editor(createEmptyDeck()),
    tools = createDeckTools(editor);
  const first = tools.execute("propose_edits", { baseVersion: 0, label: "first", edits: [{ type: "addSlide", id: "s" }] });
  const proposalId = JSON.parse(first.content).proposalId;
  const result = await tools.executeAsync(
    "propose_edits",
    {
      baseVersion: 0,
      proposalId,
      label: "revision",
      edits: [{ type: "addContent", slideId: "s", content: { ...text("body"), width: 200 } }],
    },
    async (deck, edit) => {
      tools.reject(proposalId);
      return expandLayout(deck, edit, () => ({ width: 100, height: 100 }));
    },
  );
  expect(result.isError).toBe(true);
  expect(JSON.parse(result.content)).toMatchObject({ code: "proposal-rejected", proposal: { id: proposalId, status: "rejected" } });
  expect(tools.pending()).toHaveLength(0);
  expect(editor.deck.slides).toHaveLength(0);
});

it("文書更新後も競合しない未承認提案は最新の版へ載せ直して部分修正し、古いbaseVersionは拒否する", () => {
  const editor = new Editor(createEmptyDeck()),
    tools = createDeckTools(editor);
  const first = tools.execute("propose_edits", { baseVersion: 0, label: "first", edits: [{ type: "addSlide", id: "s" }] });
  const proposalId = JSON.parse(first.content).proposalId;
  editor.transact({ operations: [{ type: "insertSlide", index: 0, slide: createSlide("user") }], origin: "user" });
  const edits = [{ type: "setSlideProps", slideId: "s", props: { notes: "修正" } }];
  const old = tools.execute("propose_edits", { baseVersion: 0, proposalId, label: "revision", edits });
  expect(old.isError).toBe(true);
  expect(JSON.parse(old.content).code).toBe("stale-base");
  expect(tools.pending()[0]!.id).toBe(proposalId);
  const result = tools.execute("propose_edits", { baseVersion: editor.version, proposalId, label: "revision", edits });
  expect(result.isError, result.content).toBe(false);
  expect(editor.deck.slides.map((s) => s.id)).toEqual(["user"]);
  const revised = JSON.parse(result.content).proposalId;
  expect(tools.proposalStatus(proposalId)).toEqual({ status: "replaced", replacedBy: revised });
  expect(tools.accept(revised).ok).toBe(true);
  expect(editor.deck.slides.map((s) => [s.id, s.notes])).toEqual([
    ["user", ""],
    ["s", "修正"],
  ]);
});

it("pt編集と未承認読み取りが再配置済みの本文・フッターを返す", () => {
  const editor = new Editor(createEmptyDeck());
  const tools = createDeckTools(editor, { measureText: (_deck, body, width) => ({ width, height: points(body.paragraphs.length * 20) }) });
  const first = tools.execute("propose_edits", { baseVersion: 0, label: "配置", edits: [command] });
  expect(first.isError, first.content).toBe(false);
  const proposalId = JSON.parse(first.content).proposalId;
  const initial = JSON.parse(tools.execute("read_deck", { includeModel: true, proposalId, slideId: "new" }).content);
  expect(initial.status).toBe("pending");
  expect(initial.slide.layout.type).toBe("rows");
  expect(JSON.parse(tools.execute("read_deck", {}).content).slides).toEqual([]);
  const revised = tools.execute("propose_edits", {
    baseVersion: 0,
    proposalId,
    label: "追記",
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
  const nextId = JSON.parse(revised.content).proposalId;
  const pending = JSON.parse(tools.execute("read_deck", { includeModel: true, proposalId: nextId, slideId: "new" }).content);
  const [title, left, right, footer] = pending.slide.elements;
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
  expect(editor.deck.slides).toEqual([]);
  // 置き換わった提案の読み取りは、置き換え先を読む。
  expect(JSON.parse(tools.execute("read_deck", { proposalId }).content)).toMatchObject({ proposalId: nextId, followedFrom: proposalId });
  expect(tools.accept(nextId).ok).toBe(true);
  expect(editor.deck.slides[0]).toEqual(pending.slide);
  // 承認後は、置き換え元のIDでも承認した直後の文書を読む。
  expect(JSON.parse(tools.execute("read_deck", { proposalId }).content)).toMatchObject({
    proposalId: nextId,
    followedFrom: proposalId,
    status: "accepted",
  });
});

it("updateContentの寸法はptで制約へ反映し、座標指定は手動配置へ切り替える", () => {
  const editor = new Editor(createEmptyDeck());
  const tools = createDeckTools(editor, { measureText: (_d, _b, width) => ({ width, height: points(20) }) });
  const proposed = tools.execute("propose_edits", {
    baseVersion: 0,
    label: "配置",
    edits: [command, { type: "updateContent", elementId: "left", width: 200, height: 100 }, { type: "reflowSlide", slideId: "new" }],
  });
  expect(proposed.isError, proposed.content).toBe(false);
  const id = JSON.parse(proposed.content).proposalId;
  const preview = tools.pending()[0]!.proposal.preview!;
  expect(preview.slides[0]!.elements[1]!.frame).toMatchObject({ cx: points(200), cy: points(100) });
  tools.accept(id);
  const rotated = tools.execute("propose_edits", {
    baseVersion: editor.version,
    label: "回転",
    edits: [
      { type: "updateContent", elementId: "left", rotation: 30 },
      { type: "reflowSlide", slideId: "new" },
    ],
  });
  expect(rotated.isError, rotated.content).toBe(false);
  const rotatedSlide = tools.pending()[0]!.proposal.preview!.slides[0]!;
  expect(rotatedSlide.elements[1]!.frame).toMatchObject({ rot: 1800000 });
  expect(rotatedSlide.layout).toEqual(editor.deck.slides[0]!.layout);
  tools.accept(JSON.parse(rotated.content).proposalId);
  const moved = tools.execute("propose_edits", {
    baseVersion: editor.version,
    label: "移動",
    edits: [{ type: "updateContent", elementId: "left", x: 10, y: 20 }],
  });
  expect(moved.isError, moved.content).toBe(false);
  expect(tools.pending()[0]!.proposal.preview!.slides[0]!.elements[1]!.frame).toMatchObject({ x: points(10), y: points(20) });
  expect(JSON.stringify(tools.pending()[0]!.proposal.preview!.slides[0]!.layout)).not.toContain('"elementId":"left"');
});

it("非同期read_deckはホストの計測済み提案を読み、計測中に破棄されたIDを返さない", async () => {
  const editor = new Editor(createEmptyDeck()),
    tools = createDeckTools(editor);
  const first = tools.execute("propose_edits", { baseVersion: 0, label: "追加", edits: [{ type: "addSlide", id: "pending" }] });
  const proposalId = JSON.parse(first.content).proposalId;
  const prepared = editor.propose({
    baseVersion: 0,
    operations: [{ type: "insertSlide", index: 0, slide: { ...createSlide("pending"), notes: "計測済み" } }],
  });
  const read = await tools.executeAsync(
    "read_deck",
    { includeModel: true, proposalId, slideId: "pending" },
    async () => [],
    async () => prepared,
  );
  expect(read.isError).toBe(false);
  expect(JSON.parse(read.content).slide.notes).toBe("計測済み");
  expect(editor.deck.slides).toEqual([]);
  const stale = await tools.executeAsync(
    "read_deck",
    { proposalId },
    async () => [],
    async () => {
      tools.reject(proposalId);
      return prepared;
    },
  );
  expect(stale.isError).toBe(true);
});

it("計測付きSDKでは削除後も残りの行を再配置する", () => {
  const editor = new Editor(createEmptyDeck());
  const tools = createDeckTools(editor, { measureText: (_d, _b, width) => ({ width, height: points(20) }) });
  const first = tools.execute("propose_edits", { baseVersion: 0, label: "配置", edits: [command] });
  tools.accept(JSON.parse(first.content).proposalId);
  const old = editor.deck.slides[0]!.elements.at(-1)!.frame.y;
  const removed = tools.execute("propose_edits", {
    baseVersion: editor.version,
    label: "削除",
    edits: [{ type: "deleteElement", elementId: "title" }],
  });
  expect(removed.isError, removed.content).toBe(false);
  expect(tools.pending()[0]!.proposal.preview!.slides[0]!.elements.at(-1)!.frame.y).toBe(old - points(30));
});

it("未承認読み取りは他ページの編集を保持して載せ直し、同じ本文の競合を拒否する", () => {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createTextBox("body", createFrame(0, 0, 1000000, 1000000), createTextBody([createParagraph([createTextRun("元の本文")])])),
    ]),
    createSlide("other"),
  );
  const editor = new Editor(deck),
    tools = createDeckTools(editor);
  const first = tools.execute("propose_edits", {
    baseVersion: 0,
    label: "本文",
    edits: [{ type: "updateContent", elementId: "body", text: "提案の本文" }],
  });
  const proposalId = JSON.parse(first.content).proposalId;
  editor.transact({ operations: [{ type: "setSlideProps", slideId: "other", props: { notes: "人の追記" } }] });
  const rebased = tools.execute("read_deck", { includeModel: true, proposalId, slideId: "other" });
  expect(rebased.isError).toBe(false);
  expect(JSON.parse(rebased.content)).toMatchObject({ version: editor.version, status: "pending", slide: { notes: "人の追記" } });
  editor.transact({
    operations: [{ type: "replaceText", elementId: "body", from: 0, to: 4, paragraphs: [createParagraph([createTextRun("人の本文")])] }],
  });
  expect(tools.execute("read_deck", { proposalId }).isError).toBe(true);
  expect(editor.deck.slides[0]!.elements[0]!.type).toBe("shape");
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
