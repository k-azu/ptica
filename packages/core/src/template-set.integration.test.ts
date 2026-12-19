import {
  createEmptyDeck,
  createFrame,
  createImage,
  createParagraph,
  createSlide,
  createTemplateSet,
  createTextBody,
  createTextBox,
  createTextRun,
  Editor,
  insertTemplateLayout,
  type ShapeElement,
  validateDeck,
  validateTemplateSet,
} from "@ptica/core";
import { expect, it } from "vitest";

function source() {
  const e = new Editor(createEmptyDeck());
  const text = (id: string, value: string) =>
    createTextBox(
      id,
      createFrame(100, 100, 2000000, 1000000),
      createTextBody([
        createParagraph([
          createTextRun(value, { fonts: { latin: { kind: "theme", value: "major" }, eastAsian: { kind: "theme", value: "major" } } }),
        ]),
      ]),
    );
  e.transact({
    operations: [
      { type: "insertSlide", index: 0, slide: createSlide("cover", [text("title", "表紙"), text("body-text", "説明")]) },
      { type: "insertSlide", index: 1, slide: createSlide("body", [text("body-title", "本編")]) },
    ],
  });
  return e.deck;
}

it("名前付きレイアウトを選択順で複製し、使用画像だけを含める", () => {
  const deck = structuredClone(source());
  deck.assets = ["used", "unused"].map((id) => ({
    id,
    kind: "image",
    uri: `asset:${id}`,
    mimeType: "image/png",
    pixelWidth: 1,
    pixelHeight: 1,
  }));
  deck.slides[0]!.elements.push(createImage("pic", "used", createFrame(0, 0, 100, 100)));
  const set = createTemplateSet(deck, " ブランド ", [
    { slideId: "body", name: "表" },
    { slideId: "cover", name: "表紙" },
  ]);
  expect(validateTemplateSet(set)).toEqual([]);
  expect(set.name).toBe("ブランド");
  expect(set.deck.slides.map((s) => s.id)).toEqual(["body", "cover"]);
  expect(set.deck.assets.map((a) => a.id)).toEqual(["used"]);
  deck.theme.colors.accent1 = "FFFFFF";
  deck.slides[0]!.notes = "書き換え";
  expect(set.deck.theme.colors.accent1).not.toBe("FFFFFF");
  expect(set.deck.slides[1]!.notes).toBe("");
});

it("retains background image assets on selected slides, masters, and master layouts", () => {
  const deck = structuredClone(source());
  deck.assets = ["slide-bg", "master-bg", "layout-bg", "unused-bg"].map((id) => ({
    id,
    kind: "image",
    uri: `asset:${id}`,
    mimeType: "image/png",
    pixelWidth: 1,
    pixelHeight: 1,
  }));
  const imageFill = (assetId: string) => ({
    kind: "image" as const,
    assetId,
    crop: { top: 0, right: 0, bottom: 0, left: 0 },
  });
  deck.masters = [
    {
      id: "m1",
      name: "Master",
      background: imageFill("master-bg"),
      elements: [],
    },
  ];
  deck.masterLayouts = [
    {
      id: "l1",
      masterId: "m1",
      name: "Layout",
      background: imageFill("layout-bg"),
      elements: [],
    },
  ];
  deck.slides[0]!.masterLayoutId = "l1";
  deck.slides[0]!.background = imageFill("slide-bg");
  deck.slides[1]!.background = imageFill("unused-bg");

  const set = createTemplateSet(deck, "Backgrounds", [{ slideId: "cover", name: "Cover" }]);
  expect(validateTemplateSet(set)).toEqual([]);
  expect(set.deck.assets.map((a) => a.id).sort()).toEqual(["layout-bg", "master-bg", "slide-bg"]);
});

it("別テーマへ追加しても参照を保持し、原本と独立した要素・配置構造を作る", () => {
  const deck = structuredClone(source());
  const slide = deck.slides[0]!;
  slide.background = { kind: "solid", color: { kind: "theme", value: "accent1", transforms: [{ kind: "lumMod", value: 50000 }] } };
  slide.layout = { type: "rows", gap: 100, padding: 100, children: slide.elements.map((el) => ({ type: "element", elementId: el.id })) };
  (slide.elements[0] as ShapeElement).fill = { kind: "solid", color: { kind: "rgb", value: "123456" } };
  const set = createTemplateSet(deck, "セット", [{ slideId: "cover", name: "表紙" }]);
  const destination = createEmptyDeck();
  destination.theme.colors.accent1 = "AABBCC";
  destination.theme.fonts.major.latin = "Arial";
  const e = new Editor(destination),
    before = e.deck;
  expect(e.transact({ operations: insertTemplateLayout(e.deck, set, "cover", "new").operations }).ok).toBe(true);
  const copied = e.deck.slides[0]!,
    title = copied.elements[0] as ShapeElement;
  expect(copied.background).toEqual(slide.background);
  expect(title.id).not.toBe(slide.elements[0]!.id);
  expect(title.fill).toEqual((slide.elements[0] as ShapeElement).fill);
  expect(title.text!.paragraphs[0]!.inlines[0]!.style.fonts.latin).toEqual({ kind: "theme", value: "major" });
  expect(copied.layout).toMatchObject({ children: [{ elementId: title.id }, { elementId: copied.elements[1]!.id }] });
  expect(e.deck.theme).toEqual(destination.theme);
  expect(validateDeck(e.deck)).toEqual([]);
  const after = e.deck;
  e.undo();
  expect(e.deck).toEqual(before);
  e.redo();
  expect(e.deck).toEqual(after);
});

it("画像IDを振り直し、寸法違い・存在しないレイアウトは原子的に拒否する", () => {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "asset", kind: "image", uri: "asset:asset", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
  deck.slides.push(createSlide("s", [createImage("pic", "asset", createFrame(0, 0, 100, 100))]));
  const set = createTemplateSet(deck, "画像", [{ slideId: "s", name: "画像" }]);
  const e = new Editor(deck);
  const result = insertTemplateLayout(e.deck, set, "s", "new");
  expect(Object.values(result.assetIds)).toEqual(["asset"]);
  expect(Object.keys(result.assetIds)).not.toEqual(["asset"]);
  expect(e.transact({ operations: result.operations }).ok).toBe(true);
  expect(validateDeck(e.deck)).toEqual([]);
  const before = e.deck;
  expect(() => insertTemplateLayout(e.deck, set, "missing", "bad")).toThrow(expect.objectContaining({ code: "not-found" }));
  expect(() => insertTemplateLayout({ ...e.deck, slideSize: { ...deck.slideSize, cx: deck.slideSize.cx + 1 } }, set, "s", "bad")).toThrow(
    "dimensions",
  );
  expect(e.deck).toBe(before);
});

it("空欄・名前重複・参照重複・不明な版・余分な属性を拒否する", () => {
  const deck = source();
  const rejected: [{ slideId: string; name: string }[], string][] = [
    [[], "invalid-template-set"],
    [[{ slideId: "cover", name: " " }], "invalid-template-set"],
    [[{ slideId: "missing", name: "表紙" }], "not-found"],
    [
      [
        { slideId: "cover", name: "同じ" },
        { slideId: "body", name: "同じ" },
      ],
      "invalid-template-set",
    ],
    [
      [
        { slideId: "cover", name: "a" },
        { slideId: "cover", name: "b" },
      ],
      "invalid-template-set",
    ],
  ];
  for (const [layouts, code] of rejected)
    expect(() => createTemplateSet(deck, "セット", layouts)).toThrow(expect.objectContaining({ code }));
  const set = createTemplateSet(deck, "セット", [{ slideId: "cover", name: "表紙" }]);
  for (const invalid of [
    { ...set, version: set.version + 1 },
    { ...set, extra: true },
    { ...set, name: " " },
    { ...set, layouts: [] },
  ])
    expect(validateTemplateSet(invalid).some((d) => d.severity === "error")).toBe(true);
});
