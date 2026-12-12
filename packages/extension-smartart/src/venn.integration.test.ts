import { Editor, ExtensionRegistry } from "@ptica/extension-office/app-api";
import {
  createEmptyDeck,
  createFrame,
  createSlide,
  type GroupElement,
  moveBy,
  setPlainText,
  validateDeck,
} from "@ptica/extension-office/model";
import {
  createVennDiagram,
  deleteSmartArtNode,
  insertSmartArtNode,
  moveSmartArtNode,
  readSmartArt,
  smartArtExtension,
} from "@ptica/extension-smartart";
import { expect, it } from "vitest";

// Replays a long random operation sequence and checks every undo and redo.
// It takes over a second in a full run, so give it room under concurrent load.
const HEAVY_TEST_TIMEOUT = 15_000;

it("挿入と項目増減・並べ替え・本文・移動を混ぜ、Undo/Redoで文書全体を復元する", { timeout: HEAVY_TEST_TIMEOUT }, () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  const editor = new Editor(deck, { extensions: smartArtExtension.model }),
    before = editor.deck;
  expect(
    editor.transact({
      operations: [
        {
          type: "insertElement",
          slideId: "s",
          parentId: null,
          index: 0,
          element: createVennDiagram("venn", createFrame(100, 200, 1000000, 1000000)),
        },
      ],
    }).ok,
  ).toBe(true);
  let seed = 321;
  for (let i = 0; i < 60; i++) {
    seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
    const nodes = readSmartArt(editor.deck.slides[0]!.elements[0] as GroupElement)!.nodes;
    const choice = seed % 5;
    const operations =
      choice === 0 && nodes.length < 7
        ? insertSmartArtNode(editor.deck, "venn", `added${i}`, nodes.length, "追加")
        : choice === 1 && nodes.length > 1
          ? deleteSmartArtNode(editor.deck, "venn", nodes.at(-1)!.modelId)
          : choice === 2
            ? moveSmartArtNode(editor.deck, "venn", nodes[0]!.modelId, nodes.length - 1)
            : choice === 3
              ? setPlainText(editor.deck, nodes[0]!.textId, `編集${i}`)
              : moveBy(editor.deck, ["venn"], seed % 1000, 1000);
    expect(editor.transact({ operations }).ok).toBe(true);
    expect(validateDeck(editor.deck)).toEqual([]);
  }
  const after = editor.deck;
  while (editor.canUndo) expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(before);
  while (editor.canRedo) expect(editor.redo()?.ok).toBe(true);
  expect(editor.deck).toEqual(after);
});
it("SmartArtの配置を独立して解き、Coreでは従来のエラーコードで報告できる", async () => {
  const drawing = await import("@ptica/drawingml");
  const diagram = await import("@ptica/drawingml/diagram");
  const core = await import("@ptica/extension-office/model");
  const artExtension = await import("./index.ts");
  const frame = drawing.createFrame(drawing.points(2), 0, drawing.inches(2), drawing.inches(3));
  expect(core.Frame).toBe(drawing.Frame);
  const art = readSmartArt(artExtension.createVennDiagram("v", frame))!;
  const definition = diagram.createVennDefinition();
  expect(art.source).toEqual(definition.source);
  expect(art.layout).toEqual(definition.layout);
  expect(artExtension.smartArtCompositeFrames(art.layout, 3, frame)).toEqual(diagram.smartArtCompositeFrames(definition.layout, 3, frame));
  expect(() => artExtension.smartArtCompositeFrames(art.layout, 8, frame)).toThrowError(
    expect.objectContaining({ code: "unsupported-smartart-layout" }),
  );
});
