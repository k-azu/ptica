import type { SmartArtCompositeLayout } from "@ptica/drawingml/diagram";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  duplicateElements,
  Editor,
  ExtensionRegistry,
  type GroupElement,
  moveBy,
  setPlainText,
  validateDeck,
} from "@ptica/extension-office/model";
import {
  bindSmartArt,
  deleteSmartArtNode,
  insertSmartArtNode,
  moveSmartArtNode,
  readSmartArt,
  type SmartArt,
  smartArtExtension,
} from "@ptica/extension-smartart";
import { expect, it } from "vitest";

function fixture() {
  const variants: SmartArtCompositeLayout["variants"] = Array.from({ length: 3 }, (_, i) => {
    const count = i + 1;
    const slots = Array.from({ length: count }, (_, i) => ({ shape: `shape${i}`, text: `text${i}` }));
    return {
      count,
      aspect: 1,
      slots,
      constraints: slots.flatMap((slot, i) =>
        [slot.shape, slot.text].flatMap((target) => [
          { target, type: "l" as const, reference: "w" as const, factor: i / count },
          { target, type: "t" as const, reference: "h" as const, factor: 0 },
          { target, type: "w" as const, reference: "w" as const, factor: 1 / count },
          { target, type: "h" as const, reference: "h" as const, factor: 1 },
        ]),
      ),
    };
  });
  const source = { name: "dataModel", namespace: "test:diagram", attributes: {}, children: [] };
  const smartArt: SmartArt = {
    layoutId: "test:composite",
    rootModelId: "0",
    nodes: [{ modelId: "1", shapeId: "shape", textId: "text", shapePresentationId: "2", textPresentationId: "3" }],
    layout: { maxChildren: 3, variants },
    source: { data: source, layout: source, colors: source, style: source },
  };
  const frame = createFrame(0, 0, 1000000, 1000000);
  const group: GroupElement = {
    type: "group",
    id: "diagram",
    name: "図",
    role: "none",
    description: "",
    frame,
    binding: bindSmartArt(smartArt),
    children: [
      createShape("shape", "ellipse", frame),
      createTextBox("text", frame, createTextBody([createParagraph([createTextRun("元の本文")])])),
    ],
  };
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [group]));
  return deck;
}

it("項目の再配置では、図形と同じ本文矩形を楕円の内接文字領域へ解決する", () => {
  const editor = new Editor(fixture(), { extensions: new ExtensionRegistry(smartArtExtension) });
  expect(editor.transact({ operations: insertSmartArtNode(editor.deck, "diagram", "added", 1, "追加") }).ok).toBe(true);
  const group = editor.deck.slides[0]!.elements[0] as GroupElement;
  expect(group.children[1]!.frame).toMatchObject({ x: 73223, y: 146447, cx: 353553, cy: 707107 });
  expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(fixture());
  expect(editor.redo()?.ok).toBe(true);
  expect(editor.deck.slides[0]!.elements[0]).toEqual(group);
});

it("SmartArtの項目を増減・並べ替え、自動配置し、本文と書式を保つ", () => {
  const source = fixture(),
    editor = new Editor(source, { extensions: new ExtensionRegistry(smartArtExtension) });
  expect(validateDeck(editor.deck)).toEqual([]);
  const before = editor.deck;
  expect(editor.transact({ operations: insertSmartArtNode(editor.deck, "diagram", "new", 1, "追加\n本文") }).ok).toBe(true);
  let group = editor.deck.slides[0]!.elements[0] as GroupElement;
  expect(readSmartArt(group)!.nodes).toHaveLength(2);
  expect(group.children[2]).toMatchObject({ frame: { x: 500000, cx: 500000 }, geometry: "ellipse" });
  expect(JSON.stringify(group.children[3])).toContain("追加");
  expect(JSON.stringify(group.children[3])).toContain("本文");
  const added = readSmartArt(group)!.nodes[1]!;
  expect(editor.transact({ operations: moveSmartArtNode(editor.deck, "diagram", added.modelId, 0) }).ok).toBe(true);
  group = editor.deck.slides[0]!.elements[0] as GroupElement;
  expect(group.children[0]).toMatchObject({ id: "new-shape", frame: { x: 0 } });
  expect(editor.transact({ operations: deleteSmartArtNode(editor.deck, "diagram", added.modelId) }).ok).toBe(true);
  group = editor.deck.slides[0]!.elements[0] as GroupElement;
  expect(readSmartArt(group)!.nodes).toHaveLength(1);
  expect(group.children).toHaveLength(2);
  expect(group.children[0]!.frame.cx).toBe(1000000);
  for (let i = 0; i < 3; i++) expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(before);
  expect(source.slides[0]!.elements[0]).toEqual(before.slides[0]!.elements[0]);
});

it("自動配置で明示した回転・反転を解除しない", () => {
  const deck = fixture(),
    source = deck.slides[0]!.elements[0] as GroupElement;
  source.children[0]!.frame.rot = 5400000;
  source.children[0]!.frame.flipH = true;
  source.children[1]!.frame.flipV = true;
  const editor = new Editor(deck, { extensions: new ExtensionRegistry(smartArtExtension) });
  expect(editor.transact({ operations: insertSmartArtNode(editor.deck, source.id, "new", 1, "追加") }).ok).toBe(true);
  const group = editor.deck.slides[0]!.elements[0] as GroupElement;
  expect(group.children[0]!.frame).toMatchObject({ rot: 5400000, flipH: true, cx: 500000 });
  expect(group.children[1]!.frame.flipV).toBe(true);
});

it("SmartArtの編集と移動・本文変更を混ぜ、全操作のUndo/Redoで同じグラフへ戻す", () => {
  const editor = new Editor(fixture(), { extensions: new ExtensionRegistry(smartArtExtension) }),
    before = editor.deck;
  let seed = 42;
  for (let i = 0; i < 40; i++) {
    seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
    const group = editor.deck.slides[0]!.elements[0] as GroupElement,
      nodes = readSmartArt(group)!.nodes;
    const choice = seed % 5;
    const ops =
      choice === 0 && nodes.length < 3
        ? insertSmartArtNode(editor.deck, "diagram", `new${i}`, nodes.length, `本文${i}`)
        : choice === 1 && nodes.length > 1
          ? deleteSmartArtNode(editor.deck, "diagram", nodes.at(-1)!.modelId)
          : choice === 2
            ? moveSmartArtNode(editor.deck, "diagram", nodes[0]!.modelId, nodes.length - 1)
            : choice === 3
              ? setPlainText(editor.deck, nodes[0]!.textId, `編集${i}`)
              : moveBy(editor.deck, ["diagram"], seed % 1000, 1000);
    expect(editor.transact({ operations: ops }).ok).toBe(true);
  }
  const after = editor.deck;
  while (editor.canUndo) expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(before);
  while (editor.canRedo) expect(editor.redo()?.ok).toBe(true);
  expect(editor.deck).toEqual(after);
});

it("複製したSmartArtは複製先の子を参照し、上限と不正な参照を拒否する", () => {
  const editor = new Editor(fixture(), { extensions: new ExtensionRegistry(smartArtExtension) });
  expect(editor.transact({ operations: duplicateElements(editor.deck, ["diagram"]) }).ok).toBe(true);
  const copy = editor.deck.slides[0]!.elements[1] as GroupElement;
  expect(readSmartArt(copy)!.nodes[0]!.shapeId).toBe(copy.children[0]!.id);
  expect(readSmartArt(copy)!.nodes[0]!.textId).toBe(copy.children[1]!.id);
  expect(readSmartArt(copy)!.nodes[0]!.shapeId).not.toBe("shape");
  const node = readSmartArt(editor.deck.slides[0]!.elements[0] as GroupElement)!.nodes[0]!;
  expect(() => deleteSmartArtNode(editor.deck, "diagram", node.modelId)).toThrow(/at least one/);
  for (let i = 0; i < 2; i++)
    expect(editor.transact({ operations: insertSmartArtNode(editor.deck, "diagram", `extra${i}`, 0, "追加") }).ok).toBe(true);
  expect(() => insertSmartArtNode(editor.deck, "diagram", "overflow", 0, "追加")).toThrow(/limit/);
  const broken = structuredClone(editor.deck);
  const binding = (broken.slides[0]!.elements[0] as GroupElement).binding!;
  binding.elements[Object.keys(binding.elements)[0]!] = "absent";
  expect(validateDeck(broken).some((d) => d.code === "missing-group-child")).toBe(true);
});
