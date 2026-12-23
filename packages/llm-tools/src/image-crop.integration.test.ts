import { reflowSlide } from "@ptica/core/engine";
// An agent gives the visible region of an image in its own pixels together with the box in points, and the image keeps its proportions.
import { createEmptyDeck, Editor, type ImageElement, inspectSlide, points } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { toolError, toolValue } from "../../../tests/fixtures/tool-results.ts";
import { createDeckTools, withEditSuggestions } from "./index.ts";

const asset = { id: "shot", kind: "image" as const, uri: "asset:shot", mimeType: "image/png" as const, pixelWidth: 400, pixelHeight: 300 };
function setup() {
  const deck = createEmptyDeck();
  deck.assets.push(asset);
  const editor = new Editor(deck);
  const tools = createDeckTools(editor);
  const run = (edits: unknown[]) => {
    const { version } = toolValue(tools.execute("read_deck", { includePt: true }));
    const result = toolValue(tools.execute("edit_deck", { baseVersion: version, title: "画像", edits }));
    if (result.error) throw new Error(JSON.stringify(result));
  };
  const image = () => editor.deck.slides[0]!.elements.find((e) => e.id === "img") as ImageElement;
  return { editor, run, image };
}

it("切り抜く範囲と幅を指定すると、範囲の縦横比で高さを決め、割合へ換算する", () => {
  const { run, image } = setup();
  run([
    { type: "addSlide", id: "s" },
    {
      type: "addContent",
      slideId: "s",
      content: { type: "image", id: "img", assetId: "shot", x: 40, y: 60, width: 200, crop: { x: 100, y: 50, width: 200, height: 100 } },
    },
  ]);
  expect(image().frame).toMatchObject({ x: points(40), y: points(60), cx: points(200), cy: points(100) });
  expect(image().crop).toEqual({ left: 25000, top: 16667, right: 25000, bottom: 50000 });
});

it("幅と高さを両方指定すると、範囲の縦横比を保って枠の中央に収める", () => {
  const { run, image } = setup();
  run([
    { type: "addSlide", id: "s" },
    {
      type: "addContent",
      slideId: "s",
      content: {
        type: "image",
        id: "img",
        assetId: "shot",
        x: 0,
        y: 0,
        width: 300,
        height: 300,
        crop: { x: 0, y: 0, width: 200, height: 100 },
      },
    },
  ]);
  expect(image().frame).toMatchObject({ x: 0, y: points(75), cx: points(300), cy: points(150) });
});

it("updateContentで表示範囲を変えても今の枠に収め、幅だけ変えると縦横比を保つ。再配置でも切り抜きを保つ", () => {
  const { editor, run, image } = setup();
  run([
    { type: "addSlide", id: "s" },
    { type: "addContent", slideId: "s", content: { type: "image", id: "img", assetId: "shot", x: 0, y: 0, width: 400, height: 300 } },
  ]);
  run([{ type: "updateContent", elementId: "img", rotation: -30, crop: { x: 0, y: 0, width: 400, height: 150 } }]);
  expect(image().frame).toMatchObject({ x: 0, y: points(75), cx: points(400), cy: points(150), rot: 19800000 });
  expect(image().crop).toEqual({ left: 0, top: 0, right: 0, bottom: 50000 });
  run([{ type: "updateContent", elementId: "img", width: 200 }]);
  expect(image().frame).toMatchObject({ cx: points(200), cy: points(75), rot: 19800000 });
  expect(image().crop).toEqual({ left: 0, top: 0, right: 0, bottom: 50000 });
  // 配置構造の中の画像でも、全体表示の再配置で切り抜きを0に戻さない。
  editor.transact({
    operations: [
      {
        type: "setSlideProps",
        slideId: "s",
        props: {
          layout: {
            type: "rows",
            gap: 0,
            padding: 0,
            children: [{ type: "element", elementId: "img", imageMode: "contain", width: points(300) }],
          },
        },
      },
    ],
    origin: "user",
  });
  editor.transact({ operations: reflowSlide(editor.deck, "s"), origin: "user" });
  expect(image().crop).toEqual({ left: 0, top: 0, right: 0, bottom: 50000 });
  expect(image().frame.cx / image().frame.cy).toBeCloseTo(400 / 150, 2);
});

it("元画像の外に出る範囲と、画像以外へのcropを拒否する", () => {
  const { editor } = setup();
  const tools = createDeckTools(editor);
  const error = (edits: unknown[]) => toolError(tools.execute("edit_deck", { baseVersion: 0, title: "x", edits })).error as string;
  expect(
    error([
      { type: "addSlide", id: "s" },
      {
        type: "addContent",
        slideId: "s",
        content: { type: "image", id: "img", assetId: "shot", width: 100, crop: { x: 300, y: 0, width: 200, height: 100 } },
      },
    ]),
  ).toContain("400×300px");
});

it("straightens a stretched image with the edit that the inspection suggests, passed on as it is", () => {
  const { editor, run, image } = setup();
  run([
    { type: "addSlide", id: "s" },
    {
      type: "addContent",
      slideId: "s",
      content: { type: "image", id: "img", assetId: "shot", x: 0, y: 0, width: 400, crop: { x: 0, y: 0, width: 400, height: 150 } },
    },
  ]);
  editor.transact({
    operations: [{ type: "setElementProps", elementId: "img", props: { frame: { ...image().frame, cy: points(300) } } }],
    origin: "user",
  });
  const [issue] = withEditSuggestions(editor.deck, "s", inspectSlide(editor.deck, "s").issues);
  expect(issue?.code).toBe("image-distorted");
  run([issue!.suggestions[0]!.edit!]);
  expect(inspectSlide(editor.deck, "s").issues).toEqual([]);
  expect(image().frame).toMatchObject({ cx: points(400), cy: points(150) });
});
