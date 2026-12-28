// DOM の構造を確かめる。実際のレイアウト（行の折り返しなど）は tests/visual で確かめる。
import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createImage,
  createLine,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  type Deck,
  degrees,
  type SlideElement,
  type TextBody,
} from "@ptica/extension-office/model";
import { createSlideView, renderSlide } from "@ptica/renderer";
import { Window } from "happy-dom";
import { describe, expect, it } from "vitest";

const doc = new Window().document as unknown as Document;

it("旧形式と標準プリセットの折れ線は同じ調整済み経路で描き、空白部分はクリックを遮らない", () => {
  const line = createLine("a", { x: 0, y: 0 }, { x: 952500, y: 476250 }, { routing: "elbow", adjustments: { adj1: 75000 } });
  const deck = createEmptyDeck();
  const preset = { ...line, id: "b", geometry: "bentConnector3" as const };
  delete preset.routing;
  deck.slides.push(createSlide("s", [line, preset]));
  const node = renderSlide(deck, deck.slides[0]!, { document: doc, showOutsideSlide: true }).element;
  const [a, b] = [...node.querySelectorAll<HTMLElement>(".cx-element")];
  expect(a!.style.pointerEvents).toBe("none");
  expect(a!.querySelector("path")!.getAttribute("d")).toBe(b!.querySelector("path")!.getAttribute("d"));
  expect(a!.querySelector("path")!.getAttribute("d")).toContain("75");
  expect(a!.querySelector("path")!.style.pointerEvents).toBe("stroke");
});

function render(deck: Deck, width = 1280) {
  return renderSlide(deck, deck.slides[0]!, { width, document: doc, resolveAssetUrl: (a) => `https://example.com/${a.id}.png` }).element;
}

function deckWith(...elements: SlideElement[]): Deck {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "img", kind: "image", mimeType: "image/png", uri: "x", pixelWidth: 10, pixelHeight: 10 });
  deck.slides.push(createSlide("s", elements));
  return deck;
}

const byId = (root: HTMLElement, id: string) => root.querySelector<HTMLElement>(`[data-element-id="${id}"]`)!;

it("Wingdingsの記号も指定フォントと元の文字で描き、文書・サイズ・色を保持する", () => {
  for (const char of ["\uf06c", "l", "\uf0a7", "§"]) {
    const body = createTextBody([
      createParagraph(
        [createTextRun("本文", { fonts: { latin: { kind: "name", value: "Arial" }, eastAsian: { kind: "name", value: "Arial" } } })],
        {
          bullet: { kind: "char", char, font: { kind: "name", value: "Wingdings" }, size: 125000 },
        },
      ),
    ]);
    const deck = deckWith(createTextBox("t", createFrame(0, 0, 3000000, 1000000), body));
    const before = structuredClone(deck);
    const marker = render(deck).querySelector<HTMLElement>(".cx-bullet")!;
    expect(marker.textContent).toBe(char);
    expect(marker.querySelector("svg,img")).toBeNull();
    expect(marker.style.width).toBe("");
    expect(marker.style.height).toBe("");
    expect(marker.style.fontFamily.split(",")[0]?.trim().replaceAll('"', "")).toBe("Wingdings");
    expect(deck).toEqual(before);
    const originalSize = parseFloat(marker.style.fontSize);
    body.paragraphs[0]!.bullet = {
      kind: "char",
      size: 100000,
      char,
      font: { kind: "name", value: "Wingdings" },
      sizePoints: 3600,
      color: { kind: "rgb", value: "FF0000" },
    };
    const fixed = render(deck).querySelector<HTMLElement>(".cx-bullet")!;
    expect(parseFloat(fixed.style.fontSize)).toBe(48);
    expect(originalSize).toBe(30);
    expect(fixed.style.color).toBe("rgb(255 0 0)");
    expect(fixed.textContent).toBe(char);
    expect(fixed.querySelector("svg,img")).toBeNull();
    body.paragraphs[0]!.bullet = { kind: "char", size: 100000, char: "l", font: { kind: "name", value: "Arial" } };
    expect(render(deck).querySelector(".cx-bullet")!.textContent).toBe("l");
    body.paragraphs[0]!.bullet = { kind: "char", size: 100000, char: "●", font: { kind: "name", value: "Arial" } };
    expect(render(deck).querySelector(".cx-bullet svg")).toBeNull();
  }
});

it("先頭段落の段落前余白を描画せず、後続の余白と保存値を保持する", () => {
  for (const anchor of ["top", "middle", "bottom"] as const) {
    for (const kind of ["points", "percent"] as const) {
      const spaceBefore = { kind, value: kind === "points" ? 1000 : 50000 };
      for (const empty of [false, true]) {
        const first = createParagraph(empty ? [] : [createTextRun("先頭")], { spaceBefore });
        const second = createParagraph([createTextRun("次")], { spaceBefore });
        const body = createTextBody([first, second], { anchor });
        const deck = deckWith(createTextBox("t", createFrame(0, 0, 3000000, 3000000), body));
        const before = structuredClone(deck);
        const paragraphs = render(deck).querySelectorAll<HTMLElement>(".cx-p");
        expect(paragraphs[0]!.style.marginTop).toBe("0px");
        expect(parseFloat(paragraphs[1]!.style.marginTop)).toBeCloseTo(kind === "points" ? 40 / 3 : 14.4, 4);
        expect(deck).toEqual(before);
      }
    }
  }
});

it("本文の端の段落余白を有効にすると先頭の前・末尾の後も描画する", () => {
  for (const anchor of ["top", "middle", "bottom"] as const)
    for (const edge of [true, false, undefined]) {
      const before = { kind: "points", value: 1000 } as const,
        after = { kind: "points", value: 600 } as const;
      const body = createTextBody(
        [
          createParagraph([createTextRun("先頭")], { spaceBefore: before, spaceAfter: after }),
          createParagraph([createTextRun("末尾")], { spaceBefore: before, spaceAfter: after }),
        ],
        { anchor, ...(edge === undefined ? {} : { paragraphSpacingAtEdges: edge }) },
      );
      const deck = deckWith(createTextBox("t", createFrame(0, 0, 3000000, 3000000), body));
      const paragraphs = render(deck).querySelectorAll<HTMLElement>(".cx-p");
      expect(parseFloat(paragraphs[0]!.style.marginTop)).toBeCloseTo(edge ? 40 / 3 : 0);
      expect(parseFloat(paragraphs[1]!.style.marginTop)).toBeCloseTo(40 / 3);
      expect(parseFloat(paragraphs[0]!.style.marginBottom)).toBeCloseTo(8);
      expect(parseFloat(paragraphs[1]!.style.marginBottom)).toBeCloseTo(edge ? 8 : 0);
    }
});

describe("renderSlide", () => {
  it("scales the slide to the requested width (EMU to px)", () => {
    const root = render(deckWith(createShape("a", "rect", createFrame(1270000, 635000, 2540000, 1270000))), 640);
    expect(root.style.width).toBe("640px");
    expect(root.style.height).toBe("360px");
    const a = byId(root, "a");
    // 1270000 EMU = 133.33px（1280px 幅）→ 640px 幅では 66.67px
    expect(parseFloat(a.style.left)).toBeCloseTo(66.67, 1);
    expect(parseFloat(a.style.width)).toBeCloseTo(133.33, 1);
  });

  it("applies rotation and flips, and keeps text unmirrored", () => {
    const body = createTextBody([createParagraph([createTextRun("x")])]);
    const root = render(
      deckWith(createShape("a", "rect", { ...createFrame(0, 0, 100, 100), rot: degrees(30), flipH: true }, { text: body })),
    );
    const a = byId(root, "a");
    expect(a.style.transform).toBe("rotate(30deg) scale(-1, 1)");
    expect(a.querySelector<HTMLElement>(".cx-text")!.style.transform).toBe("scaleX(-1)");
  });

  it("positions group children relative to the group", () => {
    const root = render(
      deckWith(
        createGroup("g", [
          createShape("c1", "rect", createFrame(95250, 95250, 95250, 95250)),
          createShape("c2", "rect", createFrame(190500, 190500, 95250, 95250)),
        ]),
      ),
    );
    expect(byId(root, "g").style.left).toBe("10px");
    expect(byId(root, "c1").style.left).toBe("0px");
    expect(byId(root, "c2").style.left).toBe("10px");
  });

  it("renders lines with arrowheads and crops images", () => {
    const root = render(
      deckWith(
        createLine("l", { x: 0, y: 0 }, { x: 952500, y: 0 }, { arrow: true }),
        createImage("i", "img", createFrame(0, 0, 952500, 952500), { crop: { left: 50000, top: 0, right: 0, bottom: 0 } }),
      ),
    );
    const svg = byId(root, "l").querySelector("svg")!;
    expect(svg.getAttribute("height")).toBe("1");
    expect(svg.querySelector(":scope > path")!.getAttribute("marker-end")).toBe(`url(#${svg.querySelector("marker")!.id})`);
    const img = byId(root, "i").querySelector("img")!;
    expect(img.style.width).toBe("200px");
    expect(img.style.left).toBe("-100px");
  });

  it("uses separate fonts for Latin and East Asian text", () => {
    const deck = deckWith(
      createTextBox("t", createFrame(0, 0, 100, 100), createTextBody([createParagraph([createTextRun("日本語 and English")])])),
    );
    deck.theme.fonts.minor = { latin: "Calibri", eastAsian: "Yu Gothic" };
    const spans = [...byId(render(deck), "t").querySelectorAll<HTMLElement>(".cx-run:not([data-end]) > span")];
    expect(spans.map((s) => [s.textContent, s.style.fontFamily.split(",")[0]])).toEqual([
      ["日本語", '"Yu Gothic"'],
      [" and English", "Calibri"],
    ]);
  });

  it("sets the paragraph's own font so the host page's CSS does not change line heights", () => {
    const deck = deckWith(
      createTextBox("t", createFrame(0, 0, 100, 100), createTextBody([createParagraph([createTextRun("日本語", { size: 1050 })])])),
    );
    deck.theme.fonts.minor = { latin: "Calibri", eastAsian: "Yu Gothic" };
    const p = byId(render(deck), "t").querySelector<HTMLElement>(".cx-p")!;
    // 10.5pt = 14px（1280px 幅）。行高の下限は段落の先頭サイズと東アジア用フォントで決める。
    expect(p.style.fontSize).toBe("14px");
    expect(p.style.fontFamily.split(",")[0]).toBe('"Yu Gothic"');
  });

  it("hangs commas and periods at line ends like PowerPoint, without trimming full-width punctuation", () => {
    const deck = deckWith(
      createTextBox(
        "t",
        createFrame(0, 0, 100, 100),
        createTextBody([createParagraph([createTextRun("文章です。句読点（、。）。」終わり。")])]),
      ),
    );
    const p = byId(render(deck), "t").querySelector<HTMLElement>(".cx-p")!;
    expect(p.style.getPropertyValue("text-spacing-trim")).toBe("space-all");
    // 前進幅を 0 にした句読点。直後が行頭に置けない文字（、。」）のものはぶら下げない。
    const marks = [...p.querySelectorAll<HTMLElement>(".cx-run span span")].filter((s) => s.style.letterSpacing.startsWith("calc"));
    expect(marks.map((m) => m.textContent)).toEqual(["。", "。"]);
    // 行の途中では空白で元の幅に戻す。段落の末尾には空白を置かない。
    expect(marks.map((m) => m.nextElementSibling?.hasAttribute("data-hang") ?? false)).toEqual([true, false]);
    expect(marks[0]!.nextElementSibling!.nextSibling?.textContent).toBe("句読点（、。）。」終わり");
  });

  it("kerns only Latin text of 12pt or larger, like PowerPoint", () => {
    const deck = deckWith(
      createTextBox(
        "t",
        createFrame(0, 0, 100, 100),
        createTextBody([createParagraph([createTextRun("AVA さしす"), createTextRun("AVA", { size: 1050 })])]),
      ),
    );
    const spans = [...byId(render(deck), "t").querySelectorAll<HTMLElement>(".cx-run:not([data-end]) > span")];
    expect(spans.map((s) => [s.textContent, s.style.fontKerning])).toEqual([
      ["AVA ", "normal"],
      ["さしす", "none"],
      ["AVA", "none"],
    ]);
  });

  it("records the values for the baseline: the largest text, its glyph font and the line height", () => {
    const deck = deckWith(
      createTextBox(
        "t",
        createFrame(0, 0, 100, 100),
        createTextBody([
          createParagraph([createTextRun("和文", { size: 1200 }), createTextRun("Large", { size: 2400 })], {
            lineSpacing: { kind: "percent", value: 150000 },
          }),
        ]),
      ),
    );
    deck.theme.fonts.minor = { latin: "Calibri", eastAsian: "Yu Gothic" };
    const p = byId(render(deck), "t").querySelector<HTMLElement>(".cx-p")!;
    // 1280px 幅では 1pt = 4/3px。行の高さは最も大きい文字（24pt = 32px）× 1.2 × 150%。
    expect(JSON.parse(p.dataset.baseline!)).toEqual({
      strutSize: 16,
      strutFamily: "Yu Gothic",
      lineHeight: "1.7999999999999998",
      size: 32,
      glyphFamily: "Calibri",
      height: 57.599999999999994,
    });
    // レイアウトのない DOM では、行高の差だけを共通に補正する。
    expect(p.style.getPropertyValue("--cx-baseline-offset")).toBe(`${(57.599999999999994 - 32 * 1.2) / 4}px`);
  });

  // How far PowerPoint 16 raises 10 pt text over 24 pt text of Meiryo in the same line, in px of a 1280 px wide slide.
  it.each([
    [undefined, 0],
    ["baseline", 0],
    ["middle", 5.92],
    ["top", 19.84],
    ["bottom", -4.16],
  ] as const)("aligns smaller text to the largest text of its line (fontAlign %s)", (fontAlign, raised) => {
    const small = (text: string) => createTextRun(text, { size: 1000 });
    const inlines = [small("before"), createTextRun("Large", { size: 2400 }), { ...small(""), type: "break" as const }, small("alone")];
    const paragraph = createParagraph(inlines, fontAlign ? { fontAlign } : {});
    const deck = deckWith(createTextBox("t", createFrame(0, 0, 3000000, 2000000), createTextBody([paragraph])));
    const fontMetrics = () => ({ ascent: 1.0601, descent: 0.4399 });
    const root = renderSlide(deck, deck.slides[0]!, { width: 1280, document: doc, fontMetrics }).element;
    const spans = [...root.querySelectorAll<HTMLElement>(".cx-run:not([data-end]) > span")];
    const shift = (text: string) => Number.parseFloat(spans.find((s) => s.textContent === text)!.style.verticalAlign || "0");
    expect(Math.abs(shift("before") - raised)).toBeLessThan(0.2);
    expect(shift("Large")).toBe(0);
    // A line of one size has nothing to align to.
    expect(shift("alone")).toBe(0);
  });

  // PowerPoint 16 puts a 60% bullet 0.129 em above the baseline of the text and a 150% bullet 0.154 em below it, in Meiryo.
  it.each([
    [60000, 0.129],
    [100000, 0],
    [150000, -0.154],
  ])("centers a bullet of %i in the line of centered text", (size, raised) => {
    const bullet = { kind: "char" as const, char: "●", size };
    const text = createTextBody([createParagraph([createTextRun("本文", { size: 1400 })], { bullet, fontAlign: "middle" })]);
    const deck = deckWith(createTextBox("t", createFrame(0, 0, 3000000, 2000000), text));
    const fontMetrics = () => ({ ascent: 1.0601, descent: 0.4399 });
    const root = renderSlide(deck, deck.slides[0]!, { width: 1280, document: doc, fontMetrics }).element;
    const marker = root.querySelector<HTMLElement>(".cx-bullet")!;
    // 0.02 em of 14 pt text, which is 18.67 px.
    expect(Math.abs(Number.parseFloat(marker.style.verticalAlign || "0") - raised * 18.67)).toBeLessThan(0.38);
  });

  it("numbers consecutive numbered paragraphs", () => {
    const numbered = (t: string, level = 0) =>
      createParagraph([createTextRun(t)], { level, bullet: { kind: "number", scheme: "arabicPeriod", startAt: 1 } });
    const body = createTextBody([
      numbered("a"),
      numbered("b"),
      numbered("b1", 1),
      numbered("c"),
      createParagraph([createTextRun("x")]),
      numbered("d"),
    ]);
    const root = render(deckWith(createTextBox("t", createFrame(0, 0, 100, 100), body)));
    expect([...root.querySelectorAll(".cx-bullet")].map((b) => b.textContent)).toEqual(["1.", "2.", "1.", "3.", "1."]);
  });
});

it("表の罫線を全セルの背景より上に描き、太い罫線の片側を隠さない", () => {
  const table = createTable("table", createFrame(0, 0, 1905000, 952500), 1, 2);
  table.cells[0]!.borders.right = { kind: "solid", color: { kind: "rgb", value: "FF0000" }, width: 95250, dash: "solid" };
  const root = render(deckWith(table));
  const el = byId(root, table.id);
  expect([...el.children].map((c) => (c.className === "cx-cell" ? "cell" : c.tagName.toLowerCase()))).toEqual([
    "cell",
    "cell",
    "svg",
    "svg",
  ]);
  const border =
    el.querySelector('line[stroke="rgb(255, 0, 0)"]') ??
    [...el.querySelectorAll("line")].find((line) => line.getAttribute("stroke-width") === "10");
  expect(border?.getAttribute("stroke-width")).toBe("10");
});

it("結合セルと隣接セルの共有罫線を重ねて塗らない", () => {
  const table = createTable("table", createFrame(0, 0, 1905000, 952500), 2, 2);
  table.cells[0]!.columnSpan = 2;
  table.cells.splice(1, 1);
  const root = byId(render(deckWith(table)), table.id);
  let sharedLength = 0;
  for (const svg of root.querySelectorAll<SVGSVGElement>(":scope > svg"))
    for (const line of svg.querySelectorAll("line")) {
      const y1 = Number(line.getAttribute("y1")) + Number.parseFloat(svg.style.top);
      const y2 = Number(line.getAttribute("y2")) + Number.parseFloat(svg.style.top);
      if (y1 === 50 && y2 === 50) sharedLength += Math.abs(Number(line.getAttribute("x2")) - Number(line.getAttribute("x1")));
    }
  expect(sharedLength).toBe(200);
});

it("ひし形の本文を標準の内接矩形へ配置する", () => {
  const body = createTextBody([createParagraph([createTextRun("本文")])]);
  const root = render(deckWith(createShape("diamond", "diamond", createFrame(0, 0, 1905000, 952500), { text: body })));
  const text = root.querySelector<HTMLElement>(".cx-text")!;
  expect(text.style.left).toBe("50px");
  expect(text.style.top).toBe("25px");
  expect(text.style.width).toBe("100px");
  expect(text.style.height).toBe("50px");
});

it("通常の空のテキストボックスには案内文字を描かない", () => {
  const element = createTextBox("empty", createFrame(0, 0, 4000000, 2000000), createTextBody([createParagraph([])]));
  const deck = deckWith(element);
  expect(
    renderSlide(deck, deck.slides[0]!, { document: doc, showPlaceholders: true }).element.querySelector(".cx-placeholder-prompt"),
  ).toBeNull();
});

it("入力枠の案内文字は実際の書式・内余白・配置で描き、本文と出力には含めない", () => {
  const body = createTextBody([createParagraph([], { endStyle: { ...createTextRun("").style, size: 3200, bold: true }, align: "right" })], {
    anchor: "bottom",
  });
  const element = createTextBox("empty", createFrame(0, 0, 4000000, 2000000), body, { placeholder: { kind: "body" } });
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [element]));
  const before = JSON.stringify(deck);
  const node = renderSlide(deck, deck.slides[0]!, { document: doc, showPlaceholders: true }).element;
  const prompt = node.querySelector<HTMLElement>(".cx-placeholder-prompt")!;
  expect(prompt.textContent).toContain("本文を入力");
  expect(prompt.getAttribute("aria-hidden")).toBe("true");
  expect(prompt.style.justifyContent).toBe("flex-end");
  const actual = createTextBox("actual", element.frame, {
    ...body,
    paragraphs: [{ ...body.paragraphs[0]!, inlines: [{ type: "text", text: "本文を入力", style: body.paragraphs[0]!.endStyle }] }],
  });
  const reference = renderSlide(deck, createSlide("ref", [actual]), { document: doc }).element.querySelector(".cx-text")!;
  expect(prompt.innerHTML).toBe(reference.innerHTML);
  expect(node.querySelector(".cx-text")!.textContent).not.toContain("本文を入力");
  expect(JSON.stringify(deck)).toBe(before);
  expect(renderSlide(deck, deck.slides[0]!, { document: doc }).element.querySelector(".cx-placeholder-prompt")).toBeNull();
});

it("draws the labels it is given for empty placeholders and for elements it cannot draw", () => {
  const body = createTextBody([createParagraph([]), createParagraph([], { level: 2 })]);
  const title = createTextBox("title", createFrame(0, 0, 4000000, 1000000), body, { placeholder: { kind: "title" } });
  const footer = createTextBox("footer", createFrame(0, 1000000, 4000000, 1000000), createTextBody([createParagraph([])]), {
    placeholder: { kind: "footer" },
  });
  const custom: SlideElement = {
    type: "custom",
    id: "custom",
    name: "",
    role: "none",
    description: "",
    frame: createFrame(0, 2000000, 1000000, 1000000),
    extension: "test:none",
    dataVersion: 1,
    data: {},
    references: { assets: {}, elements: {} },
  };
  const deck = deckWith(title, footer, custom);
  const prompts = (node: HTMLElement) =>
    [...node.querySelectorAll(".cx-placeholder-prompt")].map((prompt) => prompt.textContent!.replace(/\u200b/g, ""));
  const defaults = renderSlide(deck, deck.slides[0]!, { document: doc, showPlaceholders: true }).element;
  expect(prompts(defaults)).toEqual(["タイトルを入力3段目", "フッター"]);
  expect(defaults.querySelector('[data-element-id="custom"]')!.textContent).toBe("未対応の要素: test:none");
  const labelled = renderSlide(deck, deck.slides[0]!, {
    document: doc,
    showPlaceholders: true,
    labels: {
      placeholder: (kind) => `Add ${kind}`,
      placeholderLevel: (level) => `Level ${level + 1}`,
      unsupportedElement: (extension) => `Cannot show ${extension}`,
    },
  }).element;
  expect(prompts(labelled)).toEqual(["Add titleLevel 3", "Add footer"]);
  expect(labelled.querySelector('[data-element-id="custom"]')!.textContent).toBe("Cannot show test:none");
});

it("shows the prompt that a layout gives its placeholder, and draws it again when the layout changes", () => {
  const text = (...lines: string[]) => createTextBody(lines.map((line) => createParagraph(line ? [createTextRun(line)] : [])));
  const placeholder = (id: string, body: TextBody, sourceId?: string) =>
    createTextBox(id, createFrame(0, 0, 4000000, 1000000), body, { placeholder: { kind: "body", ...(sourceId && { sourceId }) } });
  const deck = deckWith(placeholder("empty", text(""), "slot"), placeholder("written", text("Mine"), "other"));
  const [slide] = deck.slides;
  const withPrompt = (body: TextBody): Deck => {
    const design = { name: "", background: { kind: "none" as const } };
    return {
      ...deck,
      masters: [{ ...design, id: "m", elements: [] }],
      masterLayouts: [{ ...design, id: "l", masterId: "m", elements: [placeholder("slot", body)] }],
    };
  };
  const shown = { ...slide!, masterLayoutId: "l" };
  const view = createSlideView({ document: doc, showPlaceholders: true });
  const prompts = () =>
    [...view.element.querySelectorAll<HTMLElement>(".cx-placeholder-prompt > .cx-p")]
      .filter((paragraph) => paragraph.style.visibility !== "hidden")
      .map((paragraph) => paragraph.textContent!.replace(/\u200b/g, ""));
  view.update(withPrompt(text("The goal", "", "and why")), shown);
  expect(prompts()).toEqual(["The goal", "and why"]);
  const written = view.element.querySelector('[data-element-id="written"]');
  view.update(withPrompt(text("The result")), shown);
  expect(prompts()).toEqual(["The result"]);
  expect(view.element.querySelector('[data-element-id="written"]')).toBe(written);
  view.update(withPrompt(text("")), shown);
  expect(prompts()).toEqual(["本文を入力"]);

  // The layout itself holds the prompt as its text, and names each level that has none.
  const design = withPrompt({ ...text("The goal", ""), paragraphs: text("The goal", "").paragraphs.map((p, level) => ({ ...p, level })) });
  view.update(design, design.masterLayouts![0]!);
  expect(prompts()).toEqual(["2段目"]);
});

it("編集中に本文を空に戻しても入力ホストと変換状態を保ち、案内を復元する", () => {
  const element = createTextBox("text", createFrame(0, 0, 4000000, 2000000), createTextBody([createParagraph([createTextRun("本文")])]), {
    placeholder: { kind: "body" },
  });
  const deck = deckWith(element);
  const view = createSlideView({ document: doc, showPlaceholders: true });
  view.update(deck, deck.slides[0]!);
  const text = view.element.querySelector<HTMLElement>(".cx-text")!;
  text.setAttribute("contenteditable", "true");
  text.dataset.composing = "true";
  const empty = { ...element, text: createTextBody([createParagraph([])]) };
  view.update(deck, { ...deck.slides[0]!, elements: [empty] });
  expect(view.element.querySelector(".cx-text")).toBe(text);
  expect(text.dataset.composing).toBe("true");
  expect(view.element.querySelector(".cx-placeholder-prompt")?.textContent).toContain("本文を入力");
  expect(text.textContent).not.toContain("本文を入力");
});

it("番号の専用色・フォント・割合サイズ、固定サイズ、画像の縦横比を描画する", () => {
  const body = createTextBody([
    createParagraph([createTextRun("本文", { size: 2000 })], {
      bullet: {
        kind: "number",
        scheme: "arabicPeriod",
        startAt: 7,
        color: { kind: "rgb", value: "FF0000" },
        font: { kind: "name", value: "Arial" },
        size: 50000,
      },
    }),
    createParagraph([createTextRun("本文", { size: 2000 })], { bullet: { kind: "char", char: "✓", size: 100000, sizePoints: 1200 } }),
    createParagraph([createTextRun("本文", { size: 2000 })], { bullet: { kind: "image", assetId: "img", size: 50000 } }),
  ]);
  const deck = deckWith(createTextBox("t", createFrame(0, 0, 3000000, 2000000), body));
  deck.assets[0]!.pixelWidth = 20;
  const root = render(deck),
    markers = [...root.querySelectorAll<HTMLElement>(".cx-bullet")];
  expect(markers[0]!.textContent).toBe("7.");
  expect(markers[0]!.style.color).toBe("rgb(255 0 0)");
  expect(markers[0]!.style.fontFamily).toContain("Arial");
  expect(parseFloat(markers[0]!.style.fontSize)).toBeCloseTo(40 / 3);
  expect(markers[1]!.style.fontSize).toBe("16px");
  const image = markers[2]!.querySelector("img")!;
  expect(image.src).toBe("https://example.com/img.png");
  expect(parseFloat(image.style.width) / parseFloat(image.style.height)).toBeCloseTo(2);
});

it("同じ要素を複数ビューに描いてもSVGマーカーの参照先を共有しない", () => {
  const deck = deckWith(createLine("same", { x: 0, y: 0 }, { x: 952500, y: 0 }, { arrow: true }));
  const a = render(deck),
    b = render(deck);
  const markerA = a.querySelector("marker")!,
    markerB = b.querySelector("marker")!;
  expect(markerA.id).not.toBe(markerB.id);
  expect(a.querySelector("svg > path[marker-end]")!.getAttribute("marker-end")).toBe(`url(#${markerA.id})`);
  expect(b.querySelector("svg > path[marker-end]")!.getAttribute("marker-end")).toBe(`url(#${markerB.id})`);
});

it("線端の縦横サイズを独立して指定し、正方形に縮めない", () => {
  const line = createLine("asymmetric", { x: 0, y: 0 }, { x: 952500, y: 0 }, { arrow: true });
  if (line.line.kind !== "solid") throw new Error("Line not found.");
  line.line.tailEnd = { type: "triangle", width: "lg", length: "sm" };
  const marker = render(deckWith(line)).querySelector("marker")!;
  expect(Number(marker.getAttribute("markerHeight"))).toBeGreaterThan(Number(marker.getAttribute("markerWidth")));
  expect(marker.getAttribute("preserveAspectRatio")).toBe("none");
});

it("1ptの最大の三角矢印はPowerPointの1280px直接PNGで測った約13pxを保ち、縮小表示にも追従する", () => {
  const line = createLine("arrow", { x: 0, y: 0 }, { x: 952500, y: 0 }, { arrow: true });
  if (line.line.kind !== "solid") throw new Error("Line not found.");
  line.line.width = 12700;
  line.line.tailEnd = { type: "triangle", width: "lg", length: "lg" };
  for (const width of [640, 1280]) {
    const marker = render(deckWith(line), width).querySelector("marker")!;
    expect(marker.getAttribute("markerUnits")).toBe("userSpaceOnUse");
    expect(Math.round((Number(marker.getAttribute("markerHeight")) * 1280) / width)).toBe(13);
  }
});

it("閉じた図形の輪郭に余分な矢印を付けない", () => {
  const shape = createShape("closed", "rect", createFrame(0, 0, 952500, 952500));
  const line = createLine("open", { x: 0, y: 0 }, { x: 952500, y: 0 }, { arrow: true });
  shape.line = line.line;
  expect(render(deckWith(shape)).querySelectorAll("marker")).toHaveLength(0);
  expect(render(deckWith(line)).querySelectorAll("svg > path[marker-end]")).toHaveLength(1);
});

it.each([30000, 75000, -25000])("draws a shifted run (%i) at 2/3 of its size without making room for it in the line", (baseline) => {
  const size = 1400;
  const body = createTextBody([
    createParagraph([createTextRun("本文", { size }), createTextRun("※", { size, baseline }), createTextRun("続き", { size })]),
    createParagraph([createTextRun("※", { size, baseline })]),
  ]);
  const deck = deckWith(createTextBox("t", createFrame(0, 0, 5000000, 1000000), body));
  const original = structuredClone(deck);
  const root = render(deck);
  const runs = [...root.querySelectorAll<HTMLElement>(".cx-run")];
  const normal = parseFloat(runs[0]!.style.fontSize);
  expect(parseFloat(runs[1]!.style.fontSize)).toBeCloseTo((normal * 2) / 3);
  expect(parseFloat(runs[1]!.style.verticalAlign)).toBeCloseTo((normal * baseline) / 100000);
  expect(runs[1]!.style.lineHeight).toBe("0");
  expect(runs[2]!.style.fontSize).toBe(runs[0]!.style.fontSize);
  // The height of a line with only shifted text follows its smaller glyphs.
  expect(parseFloat(root.querySelectorAll<HTMLElement>(".cx-p")[1]!.style.fontSize)).toBeCloseTo((normal * 2) / 3);
  expect(deck).toStrictEqual(original);
});

it("文書の禁則設定を切り替えると、同じ本文のビューも更新する", () => {
  const deck = deckWith(
    createTextBox("t", createFrame(0, 0, 3000000, 2000000), createTextBody([createParagraph([createTextRun("ファシリテーター")])])),
  );
  const view = createSlideView({ document: doc });
  view.update(deck, deck.slides[0]!);
  const root = view.element;
  expect(root.querySelector<HTMLElement>(".cx-p")!.style.lineBreak).toBe("strict");
  view.update({ ...deck, strictFirstAndLastChars: false }, deck.slides[0]!);
  expect(root.querySelector<HTMLElement>(".cx-p")!.style.lineBreak).toBe("loose");
  view.update(deck, deck.slides[0]!);
  expect(root.querySelector<HTMLElement>(".cx-p")!.style.lineBreak).toBe("strict");
  view.dispose();
});

it("回転・反転から独立した影はスライド上の同じ方向を保つ", () => {
  for (const rotateWithShape of [false, true])
    for (const flipH of [false, true])
      for (const flipV of [false, true]) {
        const el = createShape(
          "s",
          "rect",
          { ...createFrame(0, 0, 952500, 952500), rot: 5400000, flipH, flipV },
          { shadow: { color: { kind: "rgb", value: "000000" }, blurRadius: 0, distance: 95250, angle: 2700000, rotateWithShape } },
        );
        const node = byId(render(deckWith(el)), "s");
        const parts = [...node.style.filter.matchAll(/(-?[\d.e+-]+)px/g)].map((m) => Number(m[1]));
        const x = -parts[1]! * (flipV ? -1 : 1),
          y = parts[0]! * (flipH ? -1 : 1);
        expect(x).toBeCloseTo(rotateWithShape ? -Math.SQRT1_2 * 10 * (flipV ? -1 : 1) : Math.SQRT1_2 * 10);
        expect(y).toBeCloseTo(rotateWithShape ? Math.SQRT1_2 * 10 * (flipH ? -1 : 1) : Math.SQRT1_2 * 10);
      }
});

it("ランのカーニング無効・閾値を区別して描き、異なる書式をまとめない", () => {
  const runs = [0, 1200, 2400].map((kerning) => createTextRun("Tableau", { size: 1800, kerning }));
  const deck = deckWith(createTextBox("t", createFrame(0, 0, 6000000, 2000000), createTextBody([createParagraph(runs)])));
  expect([...render(deck).querySelectorAll<HTMLElement>(".cx-run:not([data-end]) > span")].map((s) => s.style.fontKerning)).toEqual([
    "none",
    "normal",
    "none",
  ]);
});

it("欧文の途中改行は欧文ランだけに適用し、和文の禁則を維持する", () => {
  for (const latinLineBreak of [false, true]) {
    const paragraph = createParagraph([createTextRun("https://example.com/日本語（注記）")], { latinLineBreak });
    const deck = deckWith(createTextBox("t", createFrame(0, 0, 3000000, 2000000), createTextBody([paragraph])));
    const root = render(deck);
    expect(root.querySelector<HTMLElement>(".cx-p")!.style.lineBreak).toBe("strict");
    const spans = [...root.querySelectorAll<HTMLElement>(".cx-run:not([data-end]) > span")];
    expect(spans.find((s) => s.textContent === "https://example.com/")!.style.lineBreak).toBe(latinLineBreak ? "anywhere" : "");
    expect(spans.find((s) => s.textContent!.includes("日本語"))!.style.lineBreak).toBe("");
  }
});

// PowerPoint 16.0 wraps lines whose width is a multiple of a full-width character at these margins (in pt).
it.each([
  [9, 9],
  [9.03, 9.125],
  [9.1, 9.125],
  [9.6, 9.625],
  [18.03, 18.125],
])("moves a left margin of %d pt to %d pt, and leaves that much less for the line", (margin, drawn) => {
  const body = createTextBody(
    [
      createParagraph([createTextRun("本文")], {
        bullet: { kind: "number", scheme: "arabicPeriod", startAt: 1 },
        marginLeft: Math.round(margin * 12700),
        indent: -Math.round(margin * 12700),
      }),
    ],
    { insets: { left: 0, top: 0, right: 0, bottom: 0 } },
  );
  const paragraph = render(deckWith(createTextBox("t", createFrame(0, 0, 100 * 12700, 100 * 12700), body))).querySelector<HTMLElement>(
    ".cx-p",
  )!;
  // One point is 4/3 px at this width of the slide.
  expect(parseFloat(paragraph.style.paddingLeft) * 0.75).toBeCloseTo(drawn, 3);
  expect(parseFloat(paragraph.style.width) * 0.75).toBeCloseTo(100 - drawn, 3);
});
