import { expect, it } from "vitest";
import { addTextBox, createEmptyDeck, createFrame, createSlide, Editor, fitTextBox, type TextMeasurer } from "./index.ts";

it("元の行間を保ち、自動縮小の行間削減を描画・再計測に一度だけ適用する", async () => {
  const { autoFitTextBox, getTextBody, resolvedTextBody } = await import("./index.ts");
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  const editor = new Editor(deck);
  expect(editor.transact({ operations: addTextBox(deck, "s", "t", createFrame(0, 0, 100000, 100000), "本文") }).ok).toBe(true);
  expect(
    editor.transact({
      operations: [
        {
          type: "setTextBodyProps",
          elementId: "t",
          props: { autofit: { kind: "shrinkText", fontScale: 75000, lineSpacingReduction: 20000 } },
        },
        { type: "setParagraphProps", elementId: "t", index: 0, props: { lineSpacing: { kind: "percent", value: 150000 } } },
      ],
    }).ok,
  ).toBe(true);
  const before = editor.deck;
  const raw = getTextBody(before, "t");
  expect(resolvedTextBody(raw).paragraphs[0]!.lineSpacing).toEqual({ kind: "percent", value: 130000 });
  const ops = autoFitTextBox(before, "t", (body) => {
    expect(body.paragraphs[0]!.lineSpacing).toEqual({ kind: "percent", value: 130000 });
    return { width: body.paragraphs[0]!.endStyle.size * 100, height: 50000 };
  });
  expect(editor.transact({ operations: ops }).ok).toBe(true);
  const after = getTextBody(editor.deck, "t");
  expect(after.autofit).toMatchObject({ kind: "shrinkText", lineSpacingReduction: 20000 });
  expect(after.paragraphs).toEqual(raw.paragraphs);
  expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(before);
  const fixed = { ...raw, paragraphs: raw.paragraphs.map((p) => ({ ...p, lineSpacing: { kind: "points" as const, value: 2400 } })) };
  expect(resolvedTextBody(fixed).paragraphs[0]!.lineSpacing).toEqual({ kind: "points", value: 2400 });
});

it("文字の最小寸法を守って縮小し、Undoできる。収まらない場合は変更しない", () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  const editor = new Editor(deck);
  editor.transact({ operations: addTextBox(deck, "s", "t", createFrame(0, 0, 1000000, 150000), "長い本文") });
  const measure: TextMeasurer = (body) => ({ width: 500000, height: body.paragraphs[0]!.inlines[0]!.style.size * 100 });
  const before = editor.deck;
  expect(editor.transact({ operations: fitTextBox(before, "t", "shrink", measure, 1200) }).ok).toBe(true);
  const el = editor.deck.slides[0]!.elements[0]!;
  if (el.type !== "shape") throw new Error("図形がありません");
  expect(el.text!.paragraphs[0]!.inlines[0]!.style.size).toBe(1500);
  editor.undo();
  expect(editor.deck).toEqual(before);
  expect(() => fitTextBox(before, "t", "shrink", measure, 1600)).toThrow("minimum font size");
  expect(editor.transact({ operations: fitTextBox(before, "t", "height", measure) }).ok).toBe(true);
  const original = before.slides[0]!.elements[0]!;
  if (original.type !== "shape") throw new Error("図形がありません");
  expect(editor.deck.slides[0]!.elements[0]!.frame.cy).toBe(measure(original.text!, 1000000).height);
});

it("自動調整は元の文字サイズを保ち、削除で縮小率を戻し、Undoで寸法と本文を一緒に戻す", async () => {
  const { autoFitTextBox, resolvedTextBody, setPlainText } = await import("./index.ts");
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  const measure: TextMeasurer = (body) => {
    const resolved = resolvedTextBody(body),
      size = resolved.paragraphs[0]!.endStyle.size;
    const length = resolved.paragraphs.reduce((n, p) => n + p.inlines.reduce((n, i) => n + (i.type === "text" ? i.text.length : 0), 0), 0);
    return { width: size * length * 10, height: size * 20 };
  };
  const editor = new Editor(deck, { deriveOperations: (next) => autoFitTextBox(next, "t", measure) });
  expect(editor.transact({ operations: addTextBox(deck, "s", "t", createFrame(1000, 2000, 100000, 100000), "abc") }).ok).toBe(true);
  const auto = editor.deck;
  expect(auto.slides[0]!.elements[0]!.frame).toMatchObject({ x: 1000, y: 2000, cx: 54000, cy: 36000 });
  const resize = editor.transact({
    operations: [
      { type: "setTextBodyProps", elementId: "t", props: { autofit: { kind: "shrinkText" } } },
      ...setPlainText(editor.deck, "t", "abcdefghij"),
    ],
  });
  expect(resize.ok).toBe(true);
  const shrunk = editor.deck.slides[0]!.elements[0]!;
  if (shrunk.type !== "shape") throw new Error("図形がありません");
  expect(shrunk.text!.autofit).toEqual({ kind: "shrinkText", fontScale: 30555 });
  expect(resolvedTextBody(shrunk.text!).paragraphs[0]!.endStyle.size).toBe(500);
  expect(shrunk.text!.paragraphs[0]!.endStyle.size).toBe(1800);
  expect(autoFitTextBox(editor.deck, "t", measure)).toEqual([]);
  editor.undo();
  expect(editor.deck).toEqual(auto);
  editor.redo();
  expect(editor.transact({ operations: setPlainText(editor.deck, "t", "a") }).ok).toBe(true);
  const restored = editor.deck.slides[0]!.elements[0]!;
  expect(restored.type === "shape" && restored.text!.autofit).toEqual({ kind: "shrinkText", fontScale: 100000 });
});

it("折り返しONでは幅を固定し、中央・下揃えの基準点を保って高さを変える", async () => {
  const { autoFitTextBox } = await import("./index.ts");
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  const editor = new Editor(deck);
  editor.transact({ operations: addTextBox(deck, "s", "t", createFrame(1000, 2000, 100000, 100000), "a") });
  editor.transact({ operations: [{ type: "setTextBodyProps", elementId: "t", props: { wrap: true, anchor: "bottom" } }] });
  const ops = autoFitTextBox(editor.deck, "t", () => ({ width: 20000, height: 30000 }));
  expect(ops).toEqual([{ type: "setElementProps", elementId: "t", props: { frame: createFrame(1000, 72000, 100000, 30000) } }]);
  expect(editor.transact({ operations: ops }).ok).toBe(true);
  expect(autoFitTextBox(editor.deck, "t", () => ({ width: 20000, height: 30000 }))).toEqual([]);
  expect(() => autoFitTextBox(editor.deck, "t", () => ({ width: NaN, height: 0 }))).toThrow("Invalid text measurement");
});

it("ひし形では内側の文字領域を使って自動拡張・縮小・はみ出しを判定する", async () => {
  const { createShape, createTextBody, createParagraph, createTextRun, autoFitTextBox, applyOperation, inspectSlide, shapeTextRect } =
    await import("./index.ts");
  const deck = createEmptyDeck();
  const shape = createShape("diamond", "diamond", createFrame(0, 0, 1000000, 500000), {
    text: createTextBody([createParagraph([createTextRun("本文")])], { autofit: { kind: "resizeShape" }, wrap: false }),
  });
  deck.slides.push(createSlide("s", [shape]));
  const ops = autoFitTextBox(deck, shape.id, () => ({ width: 600000, height: 300000 }));
  expect(ops).toHaveLength(1);
  const next = applyOperation(deck, ops[0]!).deck;
  expect(shapeTextRect(next.slides[0]!.elements[0] as typeof shape)).toMatchObject({ cx: 600000, cy: 300000 });
  expect(autoFitTextBox(next, shape.id, () => ({ width: 600000, height: 300000 }))).toEqual([]);
  const result = inspectSlide(deck, "s", () => ({ width: 600000, height: 300000 }));
  expect(result.issues.find((i) => i.code === "text-overflow")?.available).toEqual({ width: 500000, height: 250000 });
});

it("縮小率は前回の値から探しても、前回の値がない場合と同じ結果になり、計測が少ない", async () => {
  const { autoFitTextBox, resolvedTextBody, setPlainText } = await import("./index.ts");
  let calls = 0;
  // 文字数に比例して高さが増え、縮小率に応じて段階的に（行の折り返しのように）変わる計測。
  const measure: TextMeasurer = (body) => {
    calls++;
    const resolved = resolvedTextBody(body);
    const size = resolved.paragraphs[0]!.endStyle.size;
    const length = resolved.paragraphs.reduce((n, p) => n + p.inlines.reduce((n, i) => n + (i.type === "text" ? i.text.length : 0), 0), 0);
    const lines = Math.ceil((size * length) / 20000);
    return { width: 1000, height: lines * size * 30 };
  };
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  const editor = new Editor(deck);
  editor.transact({ operations: addTextBox(deck, "s", "t", createFrame(0, 0, 100000, 100000), "あ") });
  editor.transact({ operations: [{ type: "setTextBodyProps", elementId: "t", props: { autofit: { kind: "shrinkText" } } }] });
  const scaleOf = (ops: ReturnType<typeof autoFitTextBox>) => {
    const op = ops[0];
    return op?.type === "setTextBodyProps" && op.props.autofit?.kind === "shrinkText" ? op.props.autofit.fontScale : undefined;
  };
  const withoutHint = (text: string) => {
    editor.transact({ operations: setPlainText(editor.deck, "t", text) });
    editor.transact({ operations: [{ type: "setTextBodyProps", elementId: "t", props: { autofit: { kind: "shrinkText" } } }] });
    calls = 0;
    const scale = scaleOf(autoFitTextBox(editor.deck, "t", measure));
    return { scale, calls };
  };
  const withHint = (text: string, hint: number) => {
    editor.transact({ operations: setPlainText(editor.deck, "t", text) });
    editor.transact({
      operations: [{ type: "setTextBodyProps", elementId: "t", props: { autofit: { kind: "shrinkText", fontScale: hint } } }],
    });
    calls = 0;
    const ops = autoFitTextBox(editor.deck, "t", measure);
    return { scale: ops.length ? scaleOf(ops) : hint, calls };
  };
  for (const text of ["あ".repeat(20), "い".repeat(40), "う".repeat(80)]) {
    const exact = withoutHint(text);
    expect(exact.scale).toBeLessThan(100000);
    expect(exact.scale).toBeGreaterThan(1);
    // 前回と同じ値なら2回（と100%の確認）で決まる。
    const same = withHint(text, exact.scale!);
    expect(same).toEqual({ scale: exact.scale, calls: 3 });
    // 前回が大きすぎる・小さすぎる場合も、同じ値になる。
    for (const hint of [1, Math.max(1, exact.scale! - 3000), Math.min(99999, exact.scale! + 3000), 99999]) {
      const result = withHint(text, hint);
      expect(result.scale).toBe(exact.scale);
      expect(result.calls).toBeLessThanOrEqual(exact.calls + 2);
    }
  }
});

it("空のテキストボックスは1emと余白の幅・計測した高さになり、全削除とUndoでも戻る", async () => {
  const { autoFitTextBox, setPlainText } = await import("./index.ts");
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  const measure: TextMeasurer = (body) => ({ width: body.paragraphs[0]!.inlines.length ? 1000000 : 0, height: 200000 });
  const e = new Editor(deck, { deriveOperations: (next) => autoFitTextBox(next, "t", measure) });
  e.transact({ operations: addTextBox(deck, "s", "t", createFrame(0, 0, 1000000, 400000)) });
  const empty = e.deck;
  expect(empty.slides[0]!.elements[0]!.frame).toEqual(createFrame(0, 0, 1800 * 127 + 91440 * 2, 200000));
  e.transact({ operations: setPlainText(e.deck, "t", "入力") });
  const typed = e.deck;
  expect(typed.slides[0]!.elements[0]!.frame.cx).toBe(1000000);
  e.transact({ operations: setPlainText(e.deck, "t", "") });
  expect(e.deck).toEqual(empty);
  e.undo();
  expect(e.deck).toEqual(typed);
  e.redo();
  expect(e.deck).toEqual(empty);
  expect(autoFitTextBox(e.deck, "t", measure)).toEqual([]);
});

it("空でも折り返しの幅・固定枠・入力枠を保ち、改行は1行へ潰さない", async () => {
  const { autoFitTextBox, createTextBox, createTextBody, createParagraph } = await import("./index.ts");
  const frame = createFrame(0, 0, 1000000, 800000);
  for (const mode of ["wrap", "none", "placeholder", "shape", "lines"] as const) {
    const body = createTextBody(mode === "lines" ? [createParagraph([]), createParagraph([])] : [createParagraph([])], {
      autofit: { kind: mode === "none" ? "none" : "resizeShape" },
      wrap: mode === "wrap",
    });
    const shape = createTextBox("t", frame, body, {
      ...(mode === "placeholder" ? { placeholder: { kind: "title" } } : {}),
      ...(mode === "shape" ? { textBox: false } : {}),
    });
    const deck = createEmptyDeck();
    deck.slides.push(createSlide("s", [shape]));
    const e = new Editor(deck);
    const ops = autoFitTextBox(deck, "t", (b) => ({ width: 0, height: b.paragraphs.length * 200000 }));
    e.transact({ operations: ops });
    const after = e.deck.slides[0]!.elements[0]!.frame;
    if (mode === "wrap") expect(after).toMatchObject({ cx: 1000000, cy: 200000 });
    else if (mode === "lines") expect(after.cy).toBe(400000);
    else expect(after).toEqual(frame);
  }
});
