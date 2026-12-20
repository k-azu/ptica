import { deleteText, insertText } from "@ptica/core/engine";
import { locateElement, textLength } from "@ptica/extension-office/app-api";
// 変わったところだけ描き直した表示（createSlideView）が、最初から描いた表示と完全に一致することを、
// ランダムな編集の列で確かめる。あわせて、変わっていない要素の DOM を作り直さないことを確かめる。
import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createImage,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type Deck,
  Editor,
  moveBy,
  type Operation,
  type ShapeElement,
} from "@ptica/extension-office/model";
import { createSlideView, renderSlide } from "@ptica/renderer";
import { Window } from "happy-dom";
import { describe, expect, it } from "vitest";

// Renders and compares the view after every step of a random edit sequence.
// It takes over a second in a full run, so give it room under concurrent load.
const HEAVY_TEST_TIMEOUT = 15_000;

const doc = new Window().document as unknown as Document;
const options = { document: doc, width: 960, resolveAssetUrl: () => "https://example.com/a.png" };

function sampleDeck(): Deck {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "img", kind: "image", mimeType: "image/png", uri: "x", pixelWidth: 10, pixelHeight: 10 });
  const text = (id: string, x: number, t: string, align: "left" | "center" = "left") =>
    createTextBox(id, createFrame(x, 0, 2_000_000, 1_000_000), createTextBody([createParagraph([createTextRun(t)], { align })]));
  deck.slides.push(
    createSlide("s1", [
      text("a", 0, "文章です。続き"),
      text("b", 2_500_000, "中央揃え。", "center"),
      createShape("r", "rect", createFrame(0, 2_000_000, 500_000, 500_000)),
      createGroup("g", [createShape("g1", "ellipse", createFrame(3_000_000, 3_000_000, 400_000, 400_000))]),
      createImage("i", "img", createFrame(5_000_000, 3_000_000, 400_000, 400_000)),
    ]),
  );
  return deck;
}

/** 決まった種から作る乱数（テストを再現できるように）。 */
function random(seed: number) {
  let s = seed;
  return (n: number) => {
    s = (s * 1103515245 + 12345) % 2 ** 31;
    return s % n;
  };
}

function randomOps(editor: Editor, pick: (n: number) => number, step: number): Operation[] {
  const deck = editor.deck;
  const ids = deck.slides[0]!.elements.map((e) => e.id);
  const id = ids[pick(ids.length)]!;
  const el = locateElement(deck, id)!.element;
  const length = el.type === "shape" && el.text ? textLength(el.text) : 0;
  switch (pick(7)) {
    case 0:
      return el.type === "shape" && el.text ? insertText(deck, { elementId: id }, pick(length + 1), ["あ", "。", "A", "\n"][pick(4)]!) : [];
    case 1:
      return length > 0 ? deleteText(deck, { elementId: id }, pick(length), length) : [];
    case 2:
      return moveBy(deck, [id], pick(50_000), pick(50_000));
    case 3:
      return length > 0 ? [{ type: "formatText", elementId: id, from: 0, to: length, style: { bold: pick(2) === 0 } }] : [];
    case 4:
      return [
        {
          type: "insertElement",
          slideId: "s1",
          parentId: null,
          index: pick(ids.length + 1),
          element: createShape(`n${step}`, "rect", createFrame(pick(9_000_000), 0, 100_000, 100_000)),
        },
      ];
    case 5:
      return ids.length > 2 ? [{ type: "deleteElement", elementId: id }] : [];
    default:
      return [
        {
          type: "setSlideProps",
          slideId: "s1",
          props: { background: { kind: "solid", color: { kind: "rgb", value: pick(2) ? "FFFFFF" : "EEEEEE" } } },
        },
      ];
  }
}

describe("createSlideView", () => {
  it("移動・Undo/Redoでは本文DOMを保持し、新規描画と同じ座標になる", () => {
    const editor = new Editor(sampleDeck());
    const view = createSlideView(options);
    view.update(editor.deck, editor.deck.slides[0]!);
    const text = view.element.querySelector('.cx-element[data-element-id="a"] .cx-text');
    editor.transact({ operations: moveBy(editor.deck, ["a", "i"], 50000, 100000) });
    const check = () => {
      view.update(editor.deck, editor.deck.slides[0]!);
      expect(view.element.querySelector('.cx-element[data-element-id="a"] .cx-text')).toBe(text);
      expect(view.element.outerHTML).toBe(renderSlide(editor.deck, editor.deck.slides[0]!, options).element.outerHTML);
    };
    check();
    editor.undo();
    check();
    editor.redo();
    check();
  });
  it.each([1, 2, 3, 4])(
    "matches a fresh render after every random edit, undo and redo (seed %i)",
    { timeout: HEAVY_TEST_TIMEOUT },
    (seed) => {
      const editor = new Editor(sampleDeck());
      const view = createSlideView(options);
      const pick = random(seed);
      const check = () => {
        const slide = editor.deck.slides[0]!;
        view.update(editor.deck, slide);
        expect(view.element.outerHTML).toBe(renderSlide(editor.deck, slide, options).element.outerHTML);
      };
      check();
      for (let step = 0; step < 60; step++) {
        const r = pick(10);
        if (r === 0) editor.undo();
        else if (r === 1) editor.redo();
        else {
          const ops = randomOps(editor, pick, step);
          if (ops.length) editor.transact({ operations: ops });
        }
        check();
      }
    },
  );

  it("keeps the DOM of unchanged elements and redraws only the edited one", () => {
    const editor = new Editor(sampleDeck());
    const view = createSlideView(options);
    view.update(editor.deck, editor.deck.slides[0]!);
    const before = new Map([...view.element.children].map((n) => [(n as HTMLElement).dataset.elementId, n]));
    editor.transact({ operations: insertText(editor.deck, { elementId: "a" }, 0, "新") });
    view.update(editor.deck, editor.deck.slides[0]!);
    const after = new Map([...view.element.children].map((n) => [(n as HTMLElement).dataset.elementId, n]));
    for (const id of ["b", "r", "g", "i"]) expect(after.get(id)).toBe(before.get(id));
    expect(after.get("a")).not.toBe(before.get("a"));
    expect((locateElement(editor.deck, "a")!.element as ShapeElement).text!.paragraphs[0]!.inlines[0]).toMatchObject({
      text: "新文章です。続き",
    });
  });

  it("ホストから再受信した文書でも未変更要素のDOMを保持する", () => {
    const editor = new Editor(sampleDeck());
    const view = createSlideView(options);
    view.update(editor.deck, editor.deck.slides[0]!);
    const before = [...view.element.children];
    editor.transact({ operations: insertText(editor.deck, { elementId: "a" }, 0, "新") });
    const received = JSON.parse(JSON.stringify(editor.deck)) as Deck;
    view.update(received, received.slides[0]!);
    expect(view.element.children[0]).not.toBe(before[0]);
    for (let i = 1; i < before.length; i++) expect(view.element.children[i]).toBe(before[i]);
    expect(view.element.outerHTML).toBe(renderSlide(received, received.slides[0]!, options).element.outerHTML);
    const changed = JSON.parse(JSON.stringify(received)) as Deck;
    changed.theme.colors.accent1 = "123456";
    view.update(changed, changed.slides[0]!);
    expect(view.element.outerHTML).toBe(renderSlide(changed, changed.slides[0]!, options).element.outerHTML);
  });

  it("redraws an element after invalidate, including a child of a group", () => {
    const deck = new Editor(sampleDeck()).deck;
    const view = createSlideView(options);
    view.update(deck, deck.slides[0]!);
    const group = view.element.querySelector('[data-element-id="g"]');
    view.invalidate("g1");
    view.update(deck, deck.slides[0]!);
    expect(view.element.querySelector('[data-element-id="g"]')).not.toBe(group);
  });
});

it("編集中の本文ホストとフォーカスを保って更新し、終了後の無効化で通常表示へ戻す", () => {
  const editor = new Editor(sampleDeck());
  const view = createSlideView(options);
  doc.body.append(view.element);
  view.update(editor.deck, editor.deck.slides[0]!);
  const text = view.element.querySelector<HTMLElement>('[data-element-id="a"] > .cx-text')!;
  text.setAttribute("contenteditable", "true");
  text.focus();
  editor.transact({ operations: insertText(editor.deck, { elementId: "a" }, 0, "追記") });
  view.update(editor.deck, editor.deck.slides[0]!);
  expect(view.element.querySelector('[data-element-id="a"] > .cx-text')).toBe(text);
  expect(doc.activeElement).toBe(text);
  expect(text.textContent).toContain("追記");
  view.invalidate("a");
  view.update(editor.deck, editor.deck.slides[0]!);
  expect(view.element.outerHTML).toBe(renderSlide(editor.deck, editor.deck.slides[0]!, options).element.outerHTML);
  view.element.remove();
});

it("編集中の要素の前後で兄弟を追加・削除しても、本文のフォーカスと要素順を保つ", () => {
  const deck = sampleDeck();
  const slide = deck.slides[0]!;
  const view = createSlideView(options);
  doc.body.append(view.element);
  view.update(deck, slide);
  const text = view.element.querySelector<HTMLElement>('[data-element-id="b"] > .cx-text')!;
  text.setAttribute("contenteditable", "true");
  text.focus();
  const updated = { ...slide, elements: [slide.elements[1]!, createShape("new", "rect", createFrame(0, 0, 100, 100)), slide.elements[3]!] };
  view.update({ ...deck, slides: [updated] }, updated);
  expect([...view.element.children].map((node) => node.getAttribute("data-element-id"))).toEqual(["b", "new", "g"]);
  expect(doc.activeElement).toBe(text);
  view.dispose();
  view.element.remove();
});
