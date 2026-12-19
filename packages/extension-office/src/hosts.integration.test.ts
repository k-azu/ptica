import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextRun,
  setTableCellProps,
} from "@ptica/core";
import { loadDocument, saveDocument } from "@ptica/document";
import { createSlideSdk } from "@ptica/sdk";
import { strFromU8, unzipSync } from "fflate";
import { expect, it } from "vitest";
import { officeExtension } from "./index.ts";

it("Officeのセル書式を二つのホストで保持し、文字だけの変更・塗り直し・UndoをPPTXまで反映する", async () => {
  const minimal = createSlideSdk(),
    office = createSlideSdk(officeExtension);
  const frame = createFrame(0, 0, 2000000, 1000000),
    table = createTable("t", frame, 1, 1);
  const fill = {
    kind: "gradient" as const,
    angle: 0,
    scaled: false,
    stops: [
      { position: 0, color: { kind: "rgb" as const, value: "112233" } },
      { position: 100000, color: { kind: "rgb" as const, value: "CCDDEE" } },
    ],
    path: { kind: "rect" as const, focus: { left: 25000, top: 50000, right: 75000, bottom: 50000 } },
  };
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [table]));
  const rich = { ...deck, slides: [{ ...deck.slides[0]!, elements: [{ ...table, cells: [{ ...table.cells[0]!, fill }] }] }] };
  const author = office.createEditor(deck);
  const operations = author.command("office.setFill", { target: { elementId: "t", cellId: table.cells[0]!.id }, fill });
  expect(author.transact({ operations }).ok).toBe(true);
  const loadOffice = (bytes: Uint8Array) => office.drawingDocument(office.loadDocument(bytes).deck);
  expect(loadOffice(saveDocument(author.deck, {}))).toEqual(rich);
  const initial = (await office.exportPptx(office.storeDocument(rich))).data;
  const loaded = office.importPptx(initial).deck;
  const current = loaded.slides[0]!.elements[0]!;
  if (current.type !== "table") throw new Error("Table not found.");
  expect(current.cells[0]!.fill.extension?.extension).toBe("ptica.office.gradient");
  expect(loadDocument(office.saveDocument(rich, {})).deck.slides[0]!.elements[0]).toMatchObject({
    cells: [{ fill: { extension: { dataVersion: 1 } } }],
  });
  const basic = minimal.createEditor(loadDocument(saveDocument(loaded, {})).deck);
  const text = createTextBody([createParagraph([createTextRun("改訂")])]);
  function change(props: Parameters<typeof setTableCellProps>[3]) {
    expect(
      basic.transact({ operations: setTableCellProps(basic.deck, current.id, current.type === "table" ? current.cells[0]!.id : "", props) })
        .ok,
    ).toBe(true);
  }
  const xml = (bytes: Uint8Array) => strFromU8(unzipSync(bytes)["ppt/slides/slide1.xml"]!);
  const out = async () => xml((await office.exportPptx(loadDocument(saveDocument(basic.deck, {})).deck)).data);
  change({ text });
  expect(await out()).toContain('path="rect"');
  expect(await out()).toContain("改訂");
  const fallback = await minimal.exportPptx(basic.deck);
  expect(xml(fallback.data)).not.toContain('path="rect"');
  expect(fallback.diagnostics.map((d) => d.code)).toContain("property-extension-not-exported");
  change({ fill: { kind: "solid", color: { kind: "rgb", value: "FF0000" } } });
  expect(await out()).not.toContain('path="rect"');
  expect(await out()).toContain("FF0000");
  expect(basic.undo()?.ok).toBe(true);
  expect(await out()).toContain('path="rect"');
  expect(loadOffice(saveDocument(basic.deck, {})).slides[0]!.elements[0]).toMatchObject({ cells: [{ fill, text }] });
  expect(basic.redo()?.ok).toBe(true);
  expect(await out()).not.toContain('path="rect"');
});

it("円形の焦点領域を一点に投影し、Office側では元の領域と分岐点を復元する", () => {
  const office = createSlideSdk(officeExtension);
  const paint = {
    kind: "gradient" as const,
    angle: 0,
    scaled: false,
    stops: [
      { position: 0, color: { kind: "rgb" as const, value: "001122" } },
      { position: 100000, color: { kind: "rgb" as const, value: "FFFFFF" } },
    ],
    path: { kind: "circle" as const, focus: { left: 10000, right: 40000, top: 20000, bottom: 60000 } },
  };
  const drawing = createEmptyDeck();
  drawing.slides.push({ ...createSlide("s"), background: paint });
  const deck = office.storeDocument(drawing),
    portable = deck.slides[0]?.background;
  expect(portable).toMatchObject({ path: { focus: { left: 35000, right: 65000, top: 30000, bottom: 70000 } } });
  expect(createSlideSdk().createEditor(deck).deck.slides[0]?.background).toEqual(portable);
  expect(office.drawingDocument(deck).slides[0]?.background).toEqual(paint);
});

it("基本ホストで移動したOffice図形をネイティブ出力し、輪郭の置換とUndoを両方のホストで共有する", async () => {
  const office = createSlideSdk(officeExtension),
    minimal = createSlideSdk(),
    deck = createEmptyDeck();
  const frame = createFrame(0, 0, 1200000, 900000);
  deck.slides.push(createSlide("s", [createShape("shape", "rect", frame)]));
  const author = office.createEditor(deck);
  expect(
    author.transact({
      operations: author.command("office.setGeometry", { elementId: "shape", shape: { geometry: "star5", adjustments: { adj: 19098 } } }),
    }).ok,
  ).toBe(true);
  const basic = minimal.createEditor(loadDocument(saveDocument(author.deck, {})).deck);
  const shape = () => basic.deck.slides[0]!.elements[0];
  expect(shape()).toMatchObject({ geometry: "rect", geometryExtension: { extension: "ptica.office.geometry" } });
  expect(
    basic.transact({ operations: [{ type: "setElementProps", elementId: "shape", props: { frame: { ...frame, x: 300000 } } }] }).ok,
  ).toBe(true);
  const nativeShape = async () => strFromU8(unzipSync((await office.exportPptx(basic.deck)).data)["ppt/slides/slide1.xml"]!);
  expect(await nativeShape()).toContain('prst="star5"');
  expect(basic.transact({ operations: [{ type: "setElementProps", elementId: "shape", props: { geometry: "ellipse" } }] }).ok).toBe(true);
  expect(shape()).not.toHaveProperty("geometryExtension");
  expect(await nativeShape()).toContain('prst="ellipse"');
  expect(basic.undo()?.ok).toBe(true);
  expect(await nativeShape()).toContain('prst="star5"');
});

it("解決後に不正になるテキストボックスの輪郭を提案・確定とも履歴に入れない", () => {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createShape("t", "rect", createFrame(0, 0, 500000, 500000), {
        textBox: true,
        text: createTextBody([createParagraph([createTextRun("題")])]),
      }),
    ]),
  );
  const editor = createSlideSdk(officeExtension).createEditor(deck);
  const before = editor.deck;
  const operations = editor.command("office.setGeometry", { elementId: "t", shape: { geometry: "star5" } });
  expect(editor.propose({ baseVersion: 0, operations }).errors.map((d) => d.code)).toContain("textbox-geometry");
  expect(editor.transact({ operations }).ok).toBe(false);
  expect(editor.deck).toBe(before);
  expect(editor.version).toBe(0);
  expect(editor.canUndo).toBe(false);
});
