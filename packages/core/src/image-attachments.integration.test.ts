// 画像の一部に結び付けた囲みが、画像の移動・拡大縮小・切り抜きの変更に追従することを確かめる。
import { describe, expect, it } from "vitest";
import { applyOperation, locateElement } from "./apply.ts";
import type { Deck, ShapeElement } from "./drawing-view.ts";
import { Editor } from "./editor.ts";
import { createEmptyDeck, createFrame, createGroup, createImage, createShape, createSlide } from "./factory.ts";
import { addStandardMaster } from "./masters.ts";
import { migrateDeck } from "./migrate.ts";
import { duplicateElements, duplicateSlide } from "./object-commands.ts";
import { copyJson } from "./snapshot.ts";
import { type Diagnostic, validateDeck } from "./validate.ts";

function setup() {
  const deck: Deck = createEmptyDeck();
  deck.assets.push({ id: "a", kind: "image", uri: "asset:a", mimeType: "image/png", pixelWidth: 1000, pixelHeight: 500 });
  const image = createImage("img", "a", createFrame(1000000, 1000000, 4000000, 2000000));
  // 元画像の左上から横20%・縦40%の位置にある、幅30%・高さ20%の範囲を囲む。
  const box = createShape("box", "rect", createFrame(1800000, 1800000, 1200000, 400000), {
    fill: { kind: "none" },
    attachedTo: { elementId: "img", region: { x: 20000, y: 40000, width: 30000, height: 20000 } },
  });
  deck.slides.push(createSlide("s", [image, box]));
  return new Editor(deck);
}
const frameOf = (editor: Editor, id: string) => locateElement(editor.deck, id)!.element.frame;
const set = (editor: Editor, id: string, props: object) =>
  expect(editor.transact({ operations: [{ type: "setElementProps", elementId: id, props } as never], origin: "user" }).ok).toBe(true);

describe("画像に結び付けた囲み", () => {
  it("画像の移動と拡大縮小に追従し、Undo/Redoで戻る", () => {
    const editor = setup();
    set(editor, "img", { frame: createFrame(0, 0, 2000000, 1000000) });
    expect(frameOf(editor, "box")).toMatchObject({ x: 400000, y: 400000, cx: 600000, cy: 200000 });
    editor.undo();
    expect(frameOf(editor, "box")).toMatchObject({ x: 1800000, y: 1800000, cx: 1200000, cy: 400000 });
    editor.redo();
    expect(frameOf(editor, "box")).toMatchObject({ x: 400000, y: 400000 });
  });

  it.each(["スライド", "要素"] as const)("%sを複製すると囲みは複製した画像だけに追従する", (kind) => {
    const editor = setup();
    const ops = kind === "スライド" ? duplicateSlide(editor.deck, "s") : duplicateElements(editor.deck, ["img", "box"]);
    expect(editor.transact({ operations: ops, origin: "user" }).ok).toBe(true);
    const copied = editor.deck.slides.at(-1)!.elements;
    const image = copied.find((e) => e.type === "image" && e.id !== "img")!;
    const box = copied.find((e) => e.type === "shape" && e.id !== "box") as ShapeElement;
    expect(box.attachedTo?.elementId).toBe(image.id);
    const original = frameOf(editor, "box");
    set(editor, image.id, { frame: createFrame(0, 0, 2000000, 1000000) });
    expect(frameOf(editor, box.id)).toMatchObject({ x: 400000, y: 400000 });
    expect(frameOf(editor, "box")).toEqual(original);
  });

  it("画像の境界をまたいだ枠を同じ編集で収め、後続の名前変更で動かさない", () => {
    const editor = setup();
    const original = frameOf(editor, "box");
    set(editor, "box", { frame: createFrame(4200000, 800000, 1600000, 600000) });
    const clipped = frameOf(editor, "box");
    expect(clipped).toMatchObject({ x: 4200000, y: 1000000, cx: 800000, cy: 400000 });
    expect(editor.undo()?.ok).toBe(true);
    expect(frameOf(editor, "box")).toEqual(original);
    expect(editor.redo()?.ok).toBe(true);
    set(editor, "img", { name: "画像" });
    expect(frameOf(editor, "box")).toEqual(clipped);
  });

  it("切り抜きを変えても、元画像の同じ箇所を囲む", () => {
    const editor = setup();
    // 左半分を切り落とし、右半分を同じ枠に表示する。範囲の左端20%は見えなくなる位置へ移る。
    set(editor, "img", { crop: { left: 0, top: 0, right: 50000, bottom: 0 }, frame: createFrame(1000000, 1000000, 2000000, 2000000) });
    expect(frameOf(editor, "box")).toMatchObject({ x: 1000000 + 0.4 * 2000000, y: 1800000, cx: 0.6 * 2000000, cy: 400000 });
  });

  it("囲みだけを動かすと、範囲を付け直して以後もその位置に追従する", () => {
    const editor = setup();
    set(editor, "box", { frame: createFrame(1000000, 1000000, 400000, 200000) });
    const box = locateElement(editor.deck, "box")!.element as ShapeElement;
    expect(box.attachedTo?.region).toEqual({ x: 0, y: 0, width: 10000, height: 10000 });
    set(editor, "img", { frame: createFrame(2000000, 1000000, 4000000, 2000000) });
    expect(frameOf(editor, "box")).toMatchObject({ x: 2000000, y: 1000000 });
  });

  it("画像を削除すると、囲みはその場に残して結び付けを外す", () => {
    const editor = setup();
    expect(editor.transact({ operations: [{ type: "deleteElement", elementId: "img" }], origin: "user" }).ok).toBe(true);
    const box = locateElement(editor.deck, "box")!.element as ShapeElement;
    expect(box.attachedTo).toBeUndefined();
    expect(box.frame).toMatchObject({ x: 1800000, y: 1800000 });
  });
});

it("画像・囲みの移動、切り抜き、結び付けの付け外し、削除のランダム列を全Undo/Redoで復元する", () => {
  let seed = 7;
  const rand = () => {
    seed = (seed * 1664525 + 1013904223) >>> 0;
    return seed / 2 ** 32;
  };
  const int = (max: number) => Math.floor(rand() * (max + 1));
  for (let round = 0; round < 20; round++) {
    const editor = setup();
    const initial = editor.deck;
    let applied = 0;
    for (let i = 0; i < 12; i++) {
      const kind = int(5);
      const exists = (id: string) => Boolean(locateElement(editor.deck, id));
      const op =
        kind === 0 && exists("img")
          ? {
              type: "setElementProps",
              elementId: "img",
              props: { frame: createFrame(int(3000000), int(3000000), 1 + int(4000000), 1 + int(3000000)) },
            }
          : kind === 1 && exists("img")
            ? {
                type: "setElementProps",
                elementId: "img",
                props: { crop: { left: int(30000), top: int(30000), right: int(30000), bottom: int(30000) } },
              }
            : kind === 2 && exists("box")
              ? {
                  type: "setElementProps",
                  elementId: "box",
                  props: { frame: createFrame(int(3000000), int(3000000), 1 + int(1000000), 1 + int(1000000)) },
                }
              : kind === 3 && exists("box")
                ? {
                    type: "setElementProps",
                    elementId: "box",
                    props: {
                      attachedTo:
                        rand() < 0.3 || !exists("img")
                          ? null
                          : { elementId: "img", region: { x: int(50000), y: int(50000), width: 1 + int(40000), height: 1 + int(40000) } },
                    },
                  }
                : kind === 4 && exists("img") && rand() < 0.3
                  ? { type: "deleteElement", elementId: "img" }
                  : undefined;
      if (!op) continue;
      if (editor.transact({ operations: [op as never], origin: "user" }).ok) applied++;
    }
    const final = editor.deck;
    expect(applied).toBeGreaterThan(0);
    while (editor.canUndo) expect(editor.undo()?.ok).toBe(true);
    expect(editor.deck).toEqual(initial);
    while (editor.canRedo) expect(editor.redo()?.ok).toBe(true);
    expect(editor.deck).toEqual(final);
  }
});

it("v7の文書は変えずにv8へ移し、v7に画像への結び付けを紛れ込ませない", async () => {
  const { migrateDeck, SCHEMA_VERSION } = await import("./index.ts");
  const plain = { ...createEmptyDeck(), schemaVersion: 7 };
  expect(migrateDeck(plain)).toEqual({ ...plain, schemaVersion: SCHEMA_VERSION });
  const attached = { ...setup().deck, schemaVersion: 7 };
  expect(() => migrateDeck(attached)).toThrow("Legacy documents cannot contain image attachments");
});

describe("a shape attached to an image that is not beside it", () => {
  // Saving accepted these until validation checked attachments, so files that hold them exist.
  const targets = [
    "a missing element",
    "a shape",
    "an image in a group",
    "an image on another slide",
    "a missing element on a master",
  ] as const;
  type Target = (typeof targets)[number];
  /** A slide with the attached shape "box" and another shape "other", and the attachment target that `target` names. */
  function attached(target: Target): { deck: Deck; path: (string | number)[] } {
    let deck: Deck = createEmptyDeck();
    deck.assets.push({ id: "a", kind: "image", uri: "asset:a", mimeType: "image/png", pixelWidth: 10, pixelHeight: 10 });
    const box = createShape("box", "rect", createFrame(1000, 1000, 1000, 1000), {
      attachedTo: { elementId: "target", region: { x: 0, y: 0, width: 50000, height: 50000 } },
    });
    const other = createShape("other", "rect", createFrame(3000, 0, 1000, 1000));
    const image = createImage("target", "a", createFrame(0, 0, 2000, 2000));
    const elements = {
      "a missing element": [box, other],
      "a shape": [box, other, createShape("target", "rect", createFrame(0, 0, 2000, 2000))],
      "an image in a group": [box, other, createGroup("group", [image])],
      "an image on another slide": [box, other],
      "a missing element on a master": [other],
    }[target];
    deck.slides.push(createSlide("s", elements));
    if (target === "an image on another slide") deck.slides.push(createSlide("s2", [image]));
    if (target !== "a missing element on a master") return { deck, path: ["slides", 0, "elements", 0, "attachedTo"] };
    for (const op of addStandardMaster(deck, "master")) deck = applyOperation(deck, op).deck;
    deck = copyJson(deck);
    const master = deck.masters![0]!;
    master.elements.push(box);
    return { deck, path: ["masters", 0, "elements", master.elements.length - 1, "attachedTo"] };
  }

  it.each(targets)("fails validation when attached to %s, so an editor refuses the document", (target) => {
    const { deck, path } = attached(target);
    expect(validateDeck(deck).filter((d) => d.severity === "error")).toMatchObject([{ code: "invalid-attachment", path }]);
    expect(() => new Editor(deck)).toThrow("invalid-attachment");
  });

  it.each([8, 9].flatMap((version) => targets.map((target) => [version, target] as const)))(
    "opens a v%i document attached to %s without the attachment, warns once and keeps its slide editable",
    (version, target) => {
      const { deck, path } = attached(target);
      const input = { ...copyJson(deck), schemaVersion: version };
      const original = copyJson(input);
      const warnings: Diagnostic[] = [];
      const read = migrateDeck(input, validateDeck, (warning) => warnings.push(warning));
      expect(input).toEqual(original);
      expect(warnings).toMatchObject([{ severity: "warning", code: "invalid-attachment", path }]);
      const shape = path.slice(0, -1).reduce<unknown>((node, key) => (node as Record<string | number, unknown>)[key], read) as ShapeElement;
      expect(shape.id).toBe("box");
      expect(shape.attachedTo).toBeUndefined();
      expect(shape.frame).toEqual(createFrame(1000, 1000, 1000, 1000));
      const editor = new Editor(read);
      const renamed = editor.transact({ operations: [{ type: "setElementProps", elementId: "other", props: { name: "renamed" } }] });
      expect(renamed.ok ? [] : renamed.errors).toEqual([]);
    },
  );
});
