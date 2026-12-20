import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createImage,
  createLine,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type Deck,
  type Slide,
  type SlideElement,
  validateDeck,
  validateSlideChanges,
} from "@ptica/core/engine";
import { describe, expect, it } from "vitest";

function deckWith(...elements: SlideElement[]): Deck {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "img", kind: "image", mimeType: "image/png", uri: "memory:img", pixelWidth: 10, pixelHeight: 10 });
  deck.slides.push(createSlide("s1", elements));
  return deck;
}

const codes = (deck: unknown) => validateDeck(deck).map((d) => d.code);

describe("validateDeck", () => {
  it("accepts a deck using every element type", () => {
    const text = createTextBody([
      createParagraph([createTextRun("こんにちは"), { type: "break", style: createTextRun("x").style }, createTextRun("world")]),
    ]);
    const deck = deckWith(
      createShape("rect1", "rect", createFrame(0, 0, 914400, 914400)),
      createTextBox("tb1", createFrame(0, 0, 914400, 457200), text, { role: "title" }),
      createLine("l1", { x: 0, y: 0 }, { x: 100, y: 100 }, { arrow: true }),
      createGroup("g1", [createImage("i1", "img", createFrame(0, 0, 10, 10))]),
    );
    expect(validateDeck(deck)).toEqual([]);
  });

  it("reports schema errors with a path", () => {
    const deck = deckWith(createShape("a", "rect", { ...createFrame(0.5, 0, 10, 10), rot: 21600000 }));
    const diags = validateDeck(deck);
    expect(diags.every((d) => d.code === "schema")).toBe(true);
    expect(diags.map((d) => d.path.join("."))).toEqual(
      expect.arrayContaining(["slides.0.elements.0.frame.x", "slides.0.elements.0.frame.rot"]),
    );
  });

  it("rejects non-objects and unknown schema versions", () => {
    expect(codes(null)).toContain("schema");
    expect(codes({ ...createEmptyDeck(), schemaVersion: 999 })).toContain("schema");
  });

  it("rejects newlines and control characters in text runs", () => {
    const bad = (text: string) =>
      deckWith(createTextBox("t", createFrame(0, 0, 10, 10), createTextBody([createParagraph([createTextRun(text)])])));
    expect(codes(bad("a\nb"))).toContain("schema");
    expect(codes(bad("a\u0001"))).toContain("schema");
    expect(codes(bad("tab\tok"))).toEqual([]);
  });

  it("detects duplicate ids, including inside groups and assets", () => {
    const deck = deckWith(createGroup("g", [createShape("s1", "rect", createFrame(0, 0, 1, 1))]));
    deck.assets.push({ ...deck.assets[0]!, id: "g" });
    expect(codes(deck)).toEqual(["duplicate-id", "duplicate-id"]);
  });

  it("checks image assets and crop", () => {
    const missing = deckWith(createImage("i", "nope", createFrame(0, 0, 1, 1)));
    expect(codes(missing)).toEqual(["missing-asset"]);
    const cropped = deckWith(createImage("i", "img", createFrame(0, 0, 1, 1), { crop: { left: 60000, right: 40000, top: 0, bottom: 0 } }));
    expect(codes(cropped)).toEqual(["invalid-crop"]);
  });

  it("restricts text boxes to rectangles and warns about multiple titles", () => {
    const body = createTextBody([]);
    const deck = deckWith(
      createTextBox("a", createFrame(0, 0, 1, 1), body, { geometry: "ellipse", role: "title" }),
      createTextBox("b", createFrame(0, 0, 1, 1), body, { role: "title" }),
    );
    expect(validateDeck(deck).map((d) => [d.severity, d.code])).toEqual([
      ["error", "textbox-geometry"],
      ["warning", "multiple-titles"],
    ]);
  });
});

describe("validateSlideChanges", () => {
  /** 正しい2枚のデッキの2枚目だけを壊す。1枚目は変えない（編集の後の前提と同じ）。 */
  function broken(element: SlideElement): Deck {
    const deck = deckWith(createShape("a", "rect", createFrame(0, 0, 10, 10)));
    deck.slides.push(createSlide("s2", [element]));
    return deck;
  }

  it.each<[string, SlideElement]>([
    ["schema", createShape("b", "rect", { ...createFrame(0.5, 0, 10, 10), rot: 21600000 })],
    ["duplicate id", createShape("a", "rect", createFrame(0, 0, 10, 10))],
    ["missing asset", createImage("i", "nope", createFrame(0, 0, 10, 10))],
    ["text box geometry", createTextBox("t", createFrame(0, 0, 10, 10), createTextBody([createParagraph([])]), { geometry: "ellipse" })],
    ["valid", createShape("ok", "ellipse", createFrame(0, 0, 10, 10))],
  ])("gives the same result as validating the whole deck when only the changed slide is checked (%s)", (_, element) => {
    const deck = broken(element);
    expect(validateSlideChanges(deck, ["s2"])).toEqual(validateDeck(deck));
  });
});

it("names the slides whose objects changed, were inserted or were deleted, and no slide that only moved", async () => {
  const { changedSlideIds } = await import("./validate.ts");
  const [a, b, c] = ["a", "b", "c"].map((id) => createSlide(id));
  const before: Deck = { ...createEmptyDeck(), slides: [a!, b!, c!] };
  const edited = { ...b!, notes: "Edited" };
  expect(changedSlideIds(before, { ...before, slides: [c!, a!, b!] })).toEqual([]);
  expect(changedSlideIds(before, { ...before, slides: [a!, edited, c!] })).toEqual(["b"]);
  expect(changedSlideIds(before, { ...before, slides: [a!, edited, createSlide("d")] }).sort()).toEqual(["b", "c", "d"]);
  // A second slide with an ID already in the document is a change, which the validation then reports.
  expect(changedSlideIds(before, { ...before, slides: [a!, b!, c!, createSlide("a")] })).toEqual(["a"]);
});

it("内部スナップショットの検証再利用でも、外部の浅い凍結値や参照先の変更は検証する", async () => {
  const { validateSlideChanges } = await import("./validate.ts");
  const { Editor } = await import("./editor.ts");
  const deck = createEmptyDeck();
  const shape = createShape("cached-shape", "rect", createFrame(0, 0, 100, 100));
  deck.slides.push(createSlide("cached-slide", [shape]));
  Object.freeze(shape);
  expect(validateSlideChanges(deck, ["cached-slide"])).toEqual([]);
  shape.frame.cx = -1;
  expect(validateSlideChanges(deck, ["cached-slide"]).some((d) => d.severity === "error")).toBe(true);
  shape.frame.cx = 100;
  const editor = new Editor(deck);
  expect(
    editor.transact({ operations: [{ type: "setElementProps", elementId: shape.id, props: { frame: { ...shape.frame, x: 10 } } }] }).ok,
  ).toBe(true);
  expect(
    editor.transact({ operations: [{ type: "setElementProps", elementId: shape.id, props: { textBox: true, geometry: "ellipse" } }] }).ok,
  ).toBe(false);
});

describe("変わったスライドだけの検証", () => {
  /** 2枚の文書と、1枚目の本文だけを変えた次の版。2枚目には検査で見つかる問題がある。 */
  function versions() {
    const previous = createEmptyDeck();
    previous.slides.push(
      createSlide("a", [createTextBox("t", createFrame(0, 0, 100, 100), createTextBody([createParagraph([createTextRun("前")])]))]),
      createSlide("b", [createImage("i", "missing", createFrame(0, 0, 100, 100))]),
    );
    const slide = structuredClone(previous.slides[0]!);
    (slide.elements[0] as { text: unknown }).text = createTextBody([createParagraph([createTextRun("後")])]);
    return { previous, next: { ...previous, slides: [slide, previous.slides[1]!] } };
  }
  const codes = (list: { code: string }[]) => list.map((d) => d.code);

  it("文書の構成が同じなら、変わったスライドだけを調べる", () => {
    const { previous, next } = versions();
    expect(validateSlideChanges(next, ["a"], previous)).toEqual([]);
    // 前の版を渡さなければ文書全体を調べる。
    expect(codes(validateSlideChanges(next, ["a"]))).toContain("missing-asset");
  });

  it("変わったスライドの中の問題は見つける", () => {
    const { previous, next } = versions();
    const slide = structuredClone(next.slides[0]!);
    slide.elements[0] = createImage("t", "missing", createFrame(0, 0, 100, 100));
    expect(codes(validateSlideChanges({ ...next, slides: [slide, next.slides[1]!] }, ["a"], previous))).toContain("missing-asset");
  });

  it.each([
    ["別のスライドと同じIDの要素を足す", (slide: Slide) => slide.elements.push(createShape("i", "rect", createFrame(0, 0, 10, 10)))],
    ["要素のIDを別のスライドのIDに変える", (slide: Slide) => Object.assign(slide.elements[0]!, { id: "i" })],
  ])("%s と文書全体を調べて重複を見つける", (_, change) => {
    const { previous, next } = versions();
    const slide = structuredClone(next.slides[0]!);
    change(slide);
    expect(codes(validateSlideChanges({ ...next, slides: [slide, next.slides[1]!] }, ["a"], previous))).toContain("duplicate-id");
  });

  it("文書全体の値や一覧に渡されていないスライドが変わると、文書全体を調べる", () => {
    const { previous, next } = versions();
    const asset = {
      id: "other",
      kind: "image" as const,
      uri: "asset:other",
      mimeType: "image/png" as const,
      pixelWidth: 1,
      pixelHeight: 1,
    };
    expect(codes(validateSlideChanges({ ...next, assets: [asset] }, ["a"], previous))).toContain("missing-asset");
    const moved = structuredClone(next.slides[1]!);
    expect(codes(validateSlideChanges({ ...next, slides: [next.slides[0]!, moved] }, ["a"], previous))).toContain("missing-asset");
    expect(codes(validateSlideChanges({ ...next, slides: [...next.slides].reverse() }, ["a"], previous))).toContain("missing-asset");
  });

  it("checks only a changed slide with a custom element, and its references against the whole document", () => {
    const { previous, next } = versions();
    const custom = (target: string) =>
      ({
        id: "c",
        type: "custom",
        name: "独自",
        role: "none",
        description: "",
        extension: "test:card",
        dataVersion: 1,
        data: {},
        frame: createFrame(0, 0, 10, 10),
        references: { elements: { target }, assets: {} },
      }) as unknown as SlideElement;
    const check = (target: string) => {
      const before = { ...previous.slides[0]!, elements: [...previous.slides[0]!.elements, custom("i")] };
      const after = { ...next.slides[0]!, elements: [...next.slides[0]!.elements, custom(target)] };
      const list = validateSlideChanges({ ...next, slides: [after, next.slides[1]!] }, ["a"], {
        ...previous,
        slides: [before, previous.slides[1]!],
      });
      return codes(list);
    };
    // The image on the other slide exists, so the reference holds. Its missing asset is not reported, since the other
    // slide did not change.
    expect(check("i")).toEqual([]);
    expect(check("gone")).toEqual(["missing-element-reference"]);
  });

  it("凍結していない文書のアセットの変更を次の検証に反映する", () => {
    const { previous } = versions();
    expect(codes(validateDeck(previous))).toContain("missing-asset");
    previous.assets.push({ id: "missing", kind: "image", uri: "asset:missing", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
    expect(codes(validateDeck(previous))).not.toContain("missing-asset");
  });
});
