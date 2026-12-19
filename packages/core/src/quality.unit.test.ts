import {
  createEmptyDeck,
  createFrame,
  createImage,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextRun,
  inspectSlide,
} from "@ptica/core";
import { expect, it } from "vitest";

it("スライド外と結合セルのはみ出しをID付きで返し、未計測を区別する", () => {
  const d = createEmptyDeck();
  d.slides.push(createSlide("s", [createTable("t", createFrame(-1, 0, 3000000, 2000000), 1, 1)]));
  const before = JSON.stringify(d);
  expect(inspectSlide(d, "s")).toMatchObject({
    issues: [{ code: "outside-slide", elementId: "t", message: "The element frame extends beyond the slide." }],
    textMeasured: false,
  });
  const r = inspectSlide(d, "s", () => ({ width: 4000000, height: 3000000 }));
  expect(r.textMeasured).toBe(true);
  expect(r.issues[1]).toMatchObject({ code: "text-overflow", elementId: "t", cellId: "t.r0c0" });
  expect(JSON.stringify(d)).toBe(before);
  expect(() => inspectSlide(d, "missing")).toThrow(expect.objectContaining({ code: "not-found" }));
});

it("超過方向と移動量、文字の必要寸法を返す", () => {
  const d = createEmptyDeck();
  d.slides.push(createSlide("s", [createTable("t", createFrame(-100, d.slideSize.cy - 1000, 3000, 2000), 1, 1)]));
  const result = inspectSlide(d, "s", () => ({ width: 20000, height: 30000 }));
  expect(result.issues[0]).toMatchObject({
    overflow: { left: 100, top: 0, right: 0, bottom: 1000 },
    suggestions: [{ action: "move", dx: 100, dy: -1000 }],
  });
  expect(result.issues[1]).toMatchObject({
    available: { width: 3000, height: 2000 },
    required: { width: 20000, height: 30000 },
    excess: { width: 17000, height: 28000 },
    suggestions: [{ action: "resize-cell", width: 20000, height: 30000 }, { action: "shorten-text" }],
  });
  expect(inspectSlide(d, "s", () => ({ width: 3000 + 9525, height: 2000 + 9525 })).issues).toHaveLength(1);
});

it("余白だけに食い込む不足を区別し、図形の枠の寸法で拡張量を返す", async () => {
  const d = createEmptyDeck();
  const body = (anchor: "top" | "middle" | "bottom") =>
    createTextBody([createParagraph([createTextRun("本文")])], {
      anchor,
      insets: { left: 91440, top: 45720, right: 91440, bottom: 45720 },
    });
  d.slides.push(
    createSlide("s", [
      createShape("top", "rect", createFrame(0, 0, 1000000, 400000), { text: body("top") }),
      createShape("middle", "rect", createFrame(0, 500000, 1000000, 400000), { text: body("middle") }),
      createShape("diamond", "diamond", createFrame(0, 1000000, 1000000, 400000), { text: body("top") }),
    ]),
  );
  // 下余白（45720）以内の超過は、上揃えでは文字が枠内に描かれる。中央揃えは上下に半分ずつ溢れる。
  const r = inspectSlide(d, "s", () => ({ width: 500000, height: 440000 }));
  const issue = (id: string) => r.issues.find((i) => i.elementId === id)!;
  expect(issue("top").withinInsets).toBe(true);
  expect(issue("top").suggestions[0]).toMatchObject({ action: "resize-text", width: 1000000, height: 440000 });
  expect(issue("middle").withinInsets).toBe(true);
  expect(inspectSlide(d, "s", () => ({ width: 500000, height: 520000 })).issues.every((i) => !i.withinInsets)).toBe(true);
  // ひし形は文字領域（高さ200000）の超過分を枠に加える。
  expect(issue("diamond").suggestions[0]).toMatchObject({ height: 400000 + 240000 });
});

it("文字のない区切り線は位置だけを検査し、本文や箇条書き記号のはみ出しは検出する", () => {
  const deck = createEmptyDeck();
  const frame = createFrame(0, 0, 1000000, 12700);
  deck.slides.push(
    createSlide("s", [
      createShape("divider", "rect", frame, { text: createTextBody([]) }),
      createShape("spaces", "rect", { ...frame, x: -100 }, { text: createTextBody([createParagraph([createTextRun(" \t　")])]) }),
      createShape("label", "rect", frame, { text: createTextBody([createParagraph([createTextRun("見出し")])]) }),
      createShape("bullet", "rect", frame, {
        text: createTextBody([createParagraph([], { bullet: { kind: "char", char: "•", size: 100000 } })]),
      }),
    ]),
  );
  const report = inspectSlide(deck, "s", () => ({ width: frame.cx, height: 100000 }));
  expect(report.issues.map(({ code, elementId }) => [code, elementId])).toEqual([
    ["outside-slide", "spaces"],
    ["text-overflow", "label"],
    ["text-overflow", "bullet"],
  ]);
});

it("画像の枠と、切り抜き後に見えている範囲の縦横比が違えば、伸び縮みとして元画像のpx範囲と直し方を返す", () => {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "a", kind: "image", uri: "asset:a", mimeType: "image/png", pixelWidth: 400, pixelHeight: 300 });
  const crop = { left: 0, top: 0, right: 0, bottom: 50000 };
  deck.slides.push(
    createSlide("s", [
      // 見えている範囲は 400×150px（8:3）。8:3の枠は正しく、4:3の枠は縦に伸びている。
      createImage("ok", "a", createFrame(0, 0, 800000, 300000), { crop }),
      createImage("tall", "a", createFrame(0, 400000, 800000, 600000), { crop }),
      createImage("plain", "a", createFrame(0, 1100000, 400000, 300000)),
    ]),
  );
  const issues = inspectSlide(deck, "s").issues.filter((i) => i.code === "image-distorted");
  expect(issues.map((i) => i.elementId)).toEqual(["tall"]);
  expect(issues[0]!.message).toContain("400×150px");
  expect(issues[0]!.suggestions[0]).toMatchObject({ action: "resize", width: 800000, height: 300000 });
});
