import { PRESET_NAMES, presetOutline, resolveColor, shapeAdjustmentValues } from "@ptica/core/engine";
import { connectorPathPoints, lineEndpoints } from "@ptica/extension-office/app-api";
import { createEmptyDeck, createFrame, createShape, createSlide, type ShapeElement, validateDeck } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { exportPptx, exportPptxParts, importPptx, loadDocument, officeSdk } from "../../../tests/fixtures/office-sdk.ts";

it("全標準図形をネイティブのプリセットとして出力し、再読込で形と調整値を保持する", async () => {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide(
      "s",
      PRESET_NAMES.map((name, i) => {
        const shape = createShape(`s${i}`, name, createFrame(100000, 200000, 2000000, 1000000));
        const last = Object.entries(shapeAdjustmentValues(shape)).at(-1);
        if (last) shape.adjustments = { [last[0]]: last[1] };
        return shape;
      }),
    ),
  );
  const result = await exportPptx(deck);
  expect(result.diagnostics).toEqual([]);
  expect((await exportPptx(deck)).data).toEqual(result.data);
  const imported = importPptx(result.data);
  expect(imported.diagnostics).toEqual([]);
  expect(validateDeck(imported.deck)).toEqual([]);
  expect(imported.deck.slides[0]!.elements.map((el) => (el as ShapeElement).geometry)).toEqual(
    PRESET_NAMES.map((name) => (name === "lineInv" ? "line" : name)),
  );
  for (const [i, el] of imported.deck.slides[0]!.elements.entries())
    expect(el.frame).toEqual({ ...deck.slides[0]!.elements[i]!.frame, flipV: PRESET_NAMES[i] === "lineInv" });
  for (const [i, el] of imported.deck.slides[0]!.elements.entries()) {
    const original = deck.slides[0]!.elements[i] as ShapeElement;
    expect((el as ShapeElement).adjustments).toEqual(shapeAdjustmentValues(original));
    if (original.geometry !== "lineInv")
      expect(presetOutline((el as ShapeElement).geometry, el.frame.cx, el.frame.cy, (el as ShapeElement).adjustments)).toEqual(
        presetOutline(original.geometry, original.frame.cx, original.frame.cy, original.adjustments),
      );
  }
});

it("一部指定した円弧と矢印を、PowerPointで修復不要だった全ガイド指定で出力する", async () => {
  const deck = createEmptyDeck();
  const arrow = createShape("arrow", "rightArrow", createFrame(0, 0, 3048000, 1905000), { adjustments: { adj1: 30000 } });
  const arc = createShape("arc", "blockArc", createFrame(0, 0, 3048000, 1905000), { adjustments: { adj2: 18000000 } });
  deck.slides.push(createSlide("s", [arrow, arc]));
  const before = structuredClone(deck);
  const result = await exportPptxParts(deck);
  const xml = result.data.get("ppt/slides/slide1.xml") as string;
  expect(xml).toContain(
    '<a:prstGeom prst="rightArrow"><a:avLst><a:gd name="adj1" fmla="val 30000"/><a:gd name="adj2" fmla="val 50000"/></a:avLst>',
  );
  expect(xml).toContain(
    '<a:prstGeom prst="blockArc"><a:avLst><a:gd name="adj1" fmla="val 10800000"/><a:gd name="adj2" fmla="val 18000000"/><a:gd name="adj3" fmla="val 25000"/></a:avLst>',
  );
  expect(result.diagnostics).toEqual([]);
  expect(deck).toEqual(before);
  const canonical = (await exportPptx(deck)).data;
  arc.adjustments = { adj3: 25000, adj2: 18000000, adj1: 10800000 };
  arrow.adjustments = { adj2: 50000, adj1: 30000 };
  expect((await exportPptx(deck)).data).toEqual(canonical);
  const imported = importPptx(canonical).deck;
  const again = importPptx((await exportPptx(imported)).data).deck;
  expect(again.slides[0]!.elements.map((el) => (el as ShapeElement).adjustments)).toEqual([
    { adj1: 30000, adj2: 50000 },
    { adj1: 10800000, adj2: 18000000, adj3: 25000 },
  ]);
});

it("既定形状の空のavLstと、未知の調整値の保持を維持する", async () => {
  const deck = createEmptyDeck();
  const arc = createShape("arc", "blockArc", createFrame(0, 0, 1000000, 1000000));
  deck.slides.push(createSlide("s", [arc]));
  expect((await exportPptxParts(deck)).data.get("ppt/slides/slide1.xml")).toContain('<a:prstGeom prst="blockArc"><a:avLst></a:avLst>');
  arc.adjustments = { unknown: 1234 };
  expect((importPptx((await exportPptx(deck)).data).deck.slides[0]!.elements[0] as ShapeElement).adjustments.unknown).toBe(1234);
});
it("テーマ色の濃淡と透明度を保存しPPTXでも保持する", async () => {
  const deck = createEmptyDeck(),
    shape = createShape("s", "diamond", createFrame(0, 0, 1000000, 1000000));
  shape.fill = {
    kind: "solid",
    color: {
      kind: "theme",
      value: "accent2",
      alpha: 40000,
      transforms: [
        { kind: "lumMod", value: 60000 },
        { kind: "lumOff", value: 40000 },
      ],
    },
  };
  deck.slides.push(createSlide("slide", [shape]));
  expect(loadDocument(officeSdk.saveDocument(deck, {})).deck).toEqual(deck);
  const xml = (await exportPptxParts(deck)).data.get("ppt/slides/slide1.xml");
  expect(xml).toContain('<a:schemeClr val="accent2"><a:lumMod val="60000"/><a:lumOff val="40000"/><a:alpha val="40000"/></a:schemeClr>');
  const imported = importPptx((await exportPptx(deck)).data),
    fill = (imported.deck.slides[0]!.elements[0] as ShapeElement).fill;
  expect(imported.diagnostics).toEqual([]);
  expect(fill).toEqual(shape.fill);
  if (fill.kind === "solid") {
    const original = resolveColor(fill.color, imported.deck.theme);
    imported.deck.theme.colors.accent2 = "00FF00";
    expect(resolveColor(fill.color, imported.deck.theme)).not.toBe(original);
  }
});

it("向きを変更した折れ線を標準コネクタで書き出し、再読込で経路と端点を保持する", async () => {
  const deck = createEmptyDeck();
  const shapes = (["bentConnector3", "bentConnector4", "bentConnector5"] as const).map((geometry, i) =>
    createShape(
      `c${i}`,
      geometry,
      { ...createFrame(2000000, 0, 2000000, 4000000), rot: 5400000, flipV: true },
      { adjustments: { adj1: 75000, ...(i > 0 ? { adj2: 25000 } : {}), ...(i > 1 ? { adj3: 125000 } : {}) } },
    ),
  );
  deck.slides.push(createSlide("s", shapes));
  const result = await exportPptx(deck),
    restored = importPptx(result.data);
  expect(result.diagnostics).toEqual([]);
  expect(restored.diagnostics).toEqual([]);
  const xml = (await exportPptxParts(deck)).data.get("ppt/slides/slide1.xml") as string;
  expect(xml).not.toContain("custGeom");
  for (const [i, el] of restored.deck.slides[0]!.elements.entries()) {
    expect(lineEndpoints(el as ShapeElement)).toEqual(lineEndpoints(shapes[i]!));
    expect(connectorPathPoints(el as ShapeElement)).toEqual(connectorPathPoints(shapes[i]!));
  }
});
