import { insertConnectorDetour, insertConnectorSegmentDetour, resetConnectorRoute } from "@ptica/core/engine";
import { connectorPathPoints, lineEndpoints } from "@ptica/extension-office/app-api";
import {
  addConnector,
  createEmptyDeck,
  createFrame,
  createShape,
  createSlide,
  Editor,
  moveShapeAdjustment,
  type ShapeElement,
  shapeAdjustmentHandles,
  validateDeck,
} from "@ptica/extension-office/model";
import { strToU8, zipSync } from "fflate";
import { expect, it } from "vitest";
import { exportPptx, exportPptxParts, importPptx, loadDocument, officeSdk } from "../../../tests/fixtures/office-sdk.ts";
import { connectorGeometryXml } from "./connector-geometry.ts";

function importParts(parts: Map<string, string | Uint8Array>) {
  return importPptx(zipSync(Object.fromEntries([...parts].map(([k, v]) => [k, typeof v === "string" ? strToU8(v) : v]))));
}

it.each(["left", "top", "right"] as const)("自動折れ線の%s辺への経路と接続先を文書・PPTX往復後も編集できる", async (endSide) => {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createShape("a", "rect", createFrame(0, 0, 1000000, 1000000)),
      createShape("b", "rect", createFrame(2000000, 0, 1000000, 1000000)),
    ]),
  );
  const editor = new Editor(deck);
  expect(editor.transact({ operations: addConnector(deck, "c", "a", "b", "auto", { startSide: "right", endSide }) }).ok).toBe(true);
  expect(loadDocument(officeSdk.saveDocument(editor.deck, {})).deck).toEqual(editor.deck);
  const xml = (await exportPptxParts(editor.deck)).data.get("ppt/slides/slide1.xml") as string;
  expect(xml).toMatch(/<p:cxnSp>.*?<a:prstGeom prst="bentConnector[2-5]">/);
  expect(xml).not.toContain("<a:custGeom>");
  const output = await exportPptx(editor.deck);
  expect(output.diagnostics).toEqual([]);
  expect(output.data).toEqual((await exportPptx(editor.deck)).data);
  const restored = importPptx(output.data);
  expect(restored.diagnostics).toEqual([]);
  const [a, b, c] = restored.deck.slides[0]!.elements;
  const line = c as ShapeElement;
  expect(line).toMatchObject({
    routing: "auto",
    connections: { start: { elementId: a!.id, side: "right" }, end: { elementId: b!.id, side: endSide } },
  });
  expect(connectorPathPoints(line)).toEqual(connectorPathPoints(editor.deck.slides[0]!.elements[2] as ShapeElement));
  const reopened = new Editor(restored.deck);
  expect(
    reopened.transact({ operations: [{ type: "setElementProps", elementId: b!.id, props: { frame: { ...b!.frame, y: 2000000 } } }] }).ok,
  ).toBe(true);
  const end = lineEndpoints(reopened.deck.slides[0]!.elements[2] as ShapeElement).end;
  expect(end.y).toBe(lineEndpoints(line).end.y + 2000000);
});

it.each([false, true])("迂回経路は文書・PPTX往復で端点・折れ点・再編集を保持する（拡縮=%s）", async (scaled) => {
  const deck = createEmptyDeck(),
    original = createShape("c", "bentConnector3", { ...createFrame(2000000, 1000000, 0, 3000001), rot: 5400000, flipH: true });
  deck.slides.push(createSlide("s", [original]));
  const editor = new Editor(deck);
  expect(editor.transact({ operations: insertConnectorDetour(original, 0, { x: 1000000, y: 1500000 }) }).ok).toBe(true);
  if (scaled) {
    const s = editor.deck.slides[0]!.elements[0] as ShapeElement;
    expect(
      editor.transact({
        operations: [
          { type: "setElementProps", elementId: s.id, props: { frame: { ...s.frame, cx: s.frame.cx * 2, cy: s.frame.cy * 2 } } },
        ],
      }).ok,
    ).toBe(true);
  }
  expect(loadDocument(officeSdk.saveDocument(editor.deck, {})).deck).toEqual(editor.deck);
  const shape = editor.deck.slides[0]!.elements[0] as ShapeElement;
  const exported = await exportPptx(editor.deck);
  expect(exported.diagnostics).toEqual([]);
  expect((await exportPptx(editor.deck)).data).toEqual(exported.data);
  const xml = (await exportPptxParts(editor.deck)).data.get("ppt/slides/slide1.xml") as string;
  expect(xml).toContain('mode="freeform"');
  expect(xml).not.toContain("<p:cxnSp>");
  expect(xml).toContain("<a:custGeom>");
  expect(xml.match(/<a:ahXY /g)).toHaveLength(5);
  const result = importPptx(exported.data);
  expect(result.diagnostics).toEqual([]);
  expect(validateDeck(result.deck)).toEqual([]);
  const restored = result.deck.slides[0]!.elements[0] as ShapeElement;
  expect(connectorPathPoints(restored)).toEqual(connectorPathPoints(shape));
  expect(lineEndpoints(restored)).toEqual(lineEndpoints(shape));
  const reopened = new Editor(result.deck),
    h = shapeAdjustmentHandles(restored)[2]!;
  expect(reopened.transact({ operations: moveShapeAdjustment(restored, 2, { x: h.x + 500000, y: h.y }) }).ok).toBe(true);
  const edited = reopened.deck.slides[0]!.elements[0] as ShapeElement;
  expect(connectorPathPoints(edited)).not.toEqual(connectorPathPoints(restored));
  expect(lineEndpoints(edited)).toEqual(lineEndpoints(restored));
});

it("PPTX側で拡縮しても調整ハンドルが辺の中央にあり、再読込で経路を保持する", async () => {
  const deck = createEmptyDeck(),
    source = createShape("c", "bentConnector3", createFrame(2000000, 1000000, 0, 3000001));
  deck.slides.push(createSlide("s", [source]));
  const editor = new Editor(deck);
  expect(editor.transact({ operations: insertConnectorDetour(source, 0, { x: 1000000, y: 1500000 }) }).ok).toBe(true);
  const shape = editor.deck.slides[0]!.elements[0] as ShapeElement,
    frame = { ...shape.frame, cx: shape.frame.cx * 2, cy: shape.frame.cy * 3 };
  const parts = (await exportPptxParts(editor.deck)).data;
  const xml = (parts.get("ppt/slides/slide1.xml") as string).replace(
    `<a:ext cx="${shape.frame.cx}" cy="${shape.frame.cy}"/>`,
    `<a:ext cx="${frame.cx}" cy="${frame.cy}"/>`,
  );
  const geometry = xml.match(/<a:custGeom>([\s\S]*?)<\/a:custGeom>/)![1]!;
  // 書き出したOOXMLの式を拡縮後のw/hで評価し、パス固有の倍率も含めて画面上の位置を比較する。
  const values = new Map<string, number>([
    ["w", frame.cx],
    ["h", frame.cy],
  ]);
  const value = (name: string) => (values.has(name) ? values.get(name)! : Number(name));
  for (const gd of geometry.matchAll(/<a:gd name="([^"]+)" fmla="([^"]+)"\/>/g)) {
    const [operator, ...tokens] = gd[2]!.split(" "),
      args = tokens.map(value);
    const n = operator === "val" ? args[0]! : operator === "*/" ? (args[0]! * args[1]!) / args[2]! : (args[0]! + args[1]!) / args[2]!;
    expect(Number.isFinite(n)).toBe(true);
    values.set(gd[1]!, n);
  }
  const path = geometry.match(/<a:path\b([^>]*)>([\s\S]*?)<\/a:path>/)!;
  const sx = frame.cx / Number(path[1]!.match(/\bw="(\d+)"/)?.[1] ?? frame.cx),
    sy = frame.cy / Number(path[1]!.match(/\bh="(\d+)"/)?.[1] ?? frame.cy);
  const points = [...path[2]!.matchAll(/<a:pt x="([^"]+)" y="([^"]+)"\/>/g)].map((p) => ({ x: value(p[1]!) * sx, y: value(p[2]!) * sy }));
  const handles = [...geometry.matchAll(/<a:ahXY[^>]*><a:pos x="([^"]+)" y="([^"]+)"\/>/g)];
  expect(handles).toHaveLength(points.length - 3);
  handles.forEach((h, i) => {
    expect(value(h[1]!)).toBeCloseTo((points[i + 1]!.x + points[i + 2]!.x) / 2, 5);
    expect(value(h[2]!)).toBeCloseTo((points[i + 1]!.y + points[i + 2]!.y) / 2, 5);
  });
  parts.set("ppt/slides/slide1.xml", xml);
  const imported = importParts(parts);
  expect(imported.diagnostics).toEqual([]);
  expect(connectorPathPoints(imported.deck.slides[0]!.elements[0] as ShapeElement)).toEqual(connectorPathPoints({ ...shape, frame }));
});

it("接続辺の全16通りを標準コネクタ1本に変換し、直角回転と整数比の丸めを往復できる", async () => {
  const sides = ["top", "left", "bottom", "right"] as const;
  const deck = createEmptyDeck(),
    expected: ShapeElement[] = [];
  for (const startSide of sides)
    for (const endSide of sides) {
      const id = startSide + endSide,
        source = createEmptyDeck();
      source.slides.push(
        createSlide(id, [
          createShape(`${id}a`, "rect", createFrame(1000000, 1000000, 1400001, 1000001)),
          createShape(`${id}b`, "rect", createFrame(4100001, 2900002, 1400001, 1000001)),
        ]),
      );
      const editor = new Editor(source);
      expect(editor.transact({ operations: addConnector(source, `${id}c`, `${id}a`, `${id}b`, "auto", { startSide, endSide }) }).ok).toBe(
        true,
      );
      const slide = editor.deck.slides[0]!;
      deck.slides.push(slide);
      expected.push(slide.elements[2] as ShapeElement);
    }
  const parts = (await exportPptxParts(deck)).data;
  const result = importPptx((await exportPptx(deck)).data);
  expect(result.diagnostics).toEqual([]);
  const kinds = new Set<number>();
  for (const [i, shape] of expected.entries()) {
    const p = connectorPathPoints(shape),
      segments = p.length - 1;
    const xml = parts.get(`ppt/slides/slide${i + 1}.xml`) as string;
    expect(xml.match(/<p:cxnSp>/g)).toHaveLength(1);
    expect(xml).toContain(`prst="bentConnector${segments}"`);
    expect(xml).not.toContain("<a:custGeom>");
    kinds.add(segments);
    const [a, b, c] = result.deck.slides[i]!.elements;
    expect(c).toMatchObject({
      routing: "auto",
      connections: { start: { ...shape.connections!.start, elementId: a!.id }, end: { ...shape.connections!.end, elementId: b!.id } },
    });
    expect(connectorPathPoints(c as ShapeElement)).toEqual(p);
  }
  expect([...kinds].sort()).toEqual([2, 3, 4, 5]);
});

it.each([true, false])("PPTX側で動かした折れ位置を読み、図形への接続を保つ（拡張情報=%s）", async (keepExtension) => {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createShape("a", "rect", createFrame(0, 0, 1000000, 1000000)),
      createShape("b", "rect", createFrame(3000000, 2000000, 1000000, 1000000)),
    ]),
  );
  const editor = new Editor(deck);
  expect(editor.transact({ operations: addConnector(deck, "c", "a", "b", "auto", { startSide: "right", endSide: "left" }) }).ok).toBe(true);
  const parts = (await exportPptxParts(editor.deck)).data;
  let xml = (parts.get("ppt/slides/slide1.xml") as string).replace('name="adj1" fmla="val 50000"', 'name="adj1" fmla="val 75000"');
  if (!keepExtension) xml = xml.replace(/<a:extLst>.*?<cx:connector .*?<\/a:extLst>/, "");
  parts.set("ppt/slides/slide1.xml", xml);
  const result = importParts(parts);
  expect(result.diagnostics).toEqual([]);
  const [a, b, c] = result.deck.slides[0]!.elements;
  expect(c).toMatchObject({
    routing: "auto",
    connections: { start: { elementId: a!.id, side: "right" }, end: { elementId: b!.id, side: "left" } },
  });
  expect(connectorPathPoints(c as ShapeElement)).toEqual([
    { x: 1000000, y: 500000 },
    { x: 2500000, y: 500000 },
    { x: 2500000, y: 2500000 },
    { x: 3000000, y: 2500000 },
  ]);
  const reopened = new Editor(result.deck),
    line = () => reopened.deck.slides[0]!.elements[2] as ShapeElement;
  const adjusted = connectorPathPoints(line());
  const color = { kind: "rgb", value: "EE0000" } as const;
  expect(
    reopened.transact({ operations: [{ type: "setElementProps", elementId: b!.id, props: { fill: { kind: "solid", color } } }] }).ok,
  ).toBe(true);
  expect(connectorPathPoints(line())).toEqual(adjusted);
  const stroke = line().line;
  if (stroke.kind !== "solid") throw new Error("実線が必要です");
  expect(reopened.transact({ operations: [{ type: "setElementProps", elementId: c!.id, props: { line: { ...stroke, color } } }] }).ok).toBe(
    true,
  );
  expect(connectorPathPoints(line())).toEqual(adjusted);
  expect(reopened.transact({ operations: resetConnectorRoute(line(), reopened.deck) }).ok).toBe(true);
  expect(connectorPathPoints(line())[1]?.x).toBe(2000000);
  expect(resetConnectorRoute(line(), reopened.deck)).toEqual([]);
  expect(reopened.undo()?.ok).toBe(true);
  expect(connectorPathPoints(line())).toEqual(adjusted);
});

it("同じ高さで背を向ける接続は高さ1ptの標準形状で迂回し、拡張情報がなくても両端を接続辺へ戻す", async () => {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createShape("a", "rect", createFrame(4000000, 0, 1000000, 1000000)),
      createShape("b", "rect", createFrame(0, 0, 1000000, 1000000)),
    ]),
  );
  const editor = new Editor(deck);
  expect(editor.transact({ operations: addConnector(deck, "c", "a", "b", "auto", { startSide: "right", endSide: "left" }) }).ok).toBe(true);
  const original = editor.deck.slides[0]!.elements[2] as ShapeElement;
  const parts = (await exportPptxParts(editor.deck)).data;
  const xml = parts.get("ppt/slides/slide1.xml") as string;
  expect(xml).toContain('prst="bentConnector5"');
  expect(xml).toContain('<a:ext cx="5000000" cy="12700"/>');
  const expected = connectorPathPoints(original);
  for (const keepExtension of [true, false]) {
    parts.set("ppt/slides/slide1.xml", keepExtension ? xml : xml.replace(/<a:extLst>.*?<cx:connector .*?<\/a:extLst>/, ""));
    const imported = importParts(parts);
    expect(imported.diagnostics).toEqual([]);
    const [a, b, c] = imported.deck.slides[0]!.elements;
    expect(c).toMatchObject({
      routing: "auto",
      connections: { start: { elementId: a!.id, side: "right" }, end: { elementId: b!.id, side: "left" } },
    });
    expect(connectorPathPoints(c as ShapeElement)).toEqual(expected);
  }
});

it("自動経路のハンドルを手動調整しても、標準コネクタで書き出し手動の折れ位置を保つ", async () => {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createShape("a", "rect", createFrame(0, 0, 1000000, 1000000)),
      createShape("b", "rect", createFrame(3000000, 2000000, 1000000, 1000000)),
    ]),
  );
  const editor = new Editor(deck);
  expect(editor.transact({ operations: addConnector(deck, "c", "a", "b", "auto", { startSide: "right", endSide: "left" }) }).ok).toBe(true);
  const auto = editor.deck.slides[0]!.elements[2] as ShapeElement;
  const handle = shapeAdjustmentHandles(auto)[0]!;
  expect(editor.transact({ operations: moveShapeAdjustment(auto, 0, { ...handle, x: handle.x + 123457 }) }).ok).toBe(true);
  const manual = editor.deck.slides[0]!.elements[2] as ShapeElement;
  expect(manual.routing).toBe("elbow");
  const parts = (await exportPptxParts(editor.deck)).data;
  expect(parts.get("ppt/slides/slide1.xml")).toContain('prst="bentConnector3"');
  const { deck: restored, diagnostics } = importParts(parts);
  expect(diagnostics).toEqual([]);
  const [a, b, c] = restored.slides[0]!.elements;
  expect(c).toMatchObject({
    routing: "elbow",
    connections: { start: { elementId: a!.id, side: "right" }, end: { elementId: b!.id, side: "left" } },
  });
  expect(connectorPathPoints(c as ShapeElement)).toEqual(connectorPathPoints(manual));
});

function connected(routing: "elbow" | "auto") {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createShape("a", "rect", createFrame(0, 0, 1000000, 1000000)),
      createShape("b", "rect", createFrame(3000000, 2000000, 1000000, 1000000)),
    ]),
  );
  const editor = new Editor(deck);
  expect(editor.transact({ operations: addConnector(deck, "c", "a", "b", routing, { startSide: "right", endSide: "left" }) }).ok).toBe(
    true,
  );
  return editor;
}
it("固定カギ線はPPTX往復後も調整比率75%のまま接続先に追従する", async () => {
  const original = connected("elbow");
  expect(original.transact({ operations: [{ type: "setElementProps", elementId: "c", props: { adjustments: { adj1: 75000 } } }] }).ok).toBe(
    true,
  );
  const reopened = new Editor(importPptx((await exportPptx(original.deck)).data).deck);
  for (const editor of [original, reopened]) {
    const [, b, c] = editor.deck.slides[0]!.elements;
    expect(c).toMatchObject({ routing: "elbow", adjustments: { adj1: 75000 } });
    expect(
      editor.transact({ operations: [{ type: "setElementProps", elementId: b!.id, props: { frame: { ...b!.frame, x: 4000000 } } }] }).ok,
    ).toBe(true);
    expect(connectorPathPoints(editor.deck.slides[0]!.elements[2] as ShapeElement)[1]?.x).toBe(3250000);
  }
});
it("長い迂回は標準コネクタで接続し、旧形式を含め往復後も1本の経路として追従する", async () => {
  const source = connected("auto");
  expect(
    source.transact({
      operations: insertConnectorSegmentDetour(source.deck.slides[0]!.elements[2] as ShapeElement, 0, { x: 0, y: 300000 }),
    }).ok,
  ).toBe(true);
  const c = source.deck.slides[0]!.elements[2] as ShapeElement;
  const parts = (await exportPptxParts(source.deck)).data;
  const part = "ppt/slides/slide1.xml";
  const xml = parts.get(part) as string;
  expect(xml).not.toContain("<a:custGeom>");
  expect(xml.match(/<p:cxnSp>/g)).toHaveLength(2);
  expect(xml.match(/<a:(?:stCxn|endCxn) /g)).toHaveLength(4);
  expect(xml.match(/type="triangle"/g)).toHaveLength(1);
  // PowerPointで一部分だけ書式を変えた場合、再結合でその編集を消さない。
  let segment = 0;
  const restyled = xml.replace(/<p:cxnSp>.*?<\/p:cxnSp>/g, (line) =>
    ++segment === 2 ? line.replace(/<a:ln w="\d+"/, '<a:ln w="63500"') : line,
  );
  parts.set(part, restyled);
  const split = importParts(parts);
  expect(split.diagnostics).toEqual([]);
  const [, , first, joint, last] = split.deck.slides[0]!.elements;
  expect(first).toMatchObject({ connections: { end: { elementId: joint!.id } } });
  expect(last).toMatchObject({ line: { width: 63500 }, connections: { start: { elementId: joint!.id } } });
  const f = c.frame;
  const old = xml.replace(
    /<p:cxnSp>.*<\/p:cxnSp>/,
    `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="4" name="旧コネクタ"/><p:cNvCxnSpPr><a:stCxn id="2" idx="3"/><a:endCxn id="3" idx="1"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm><a:off x="${f.x}" y="${f.y}"/><a:ext cx="${f.cx}" cy="${f.cy}"/></a:xfrm>${connectorGeometryXml(c)}</p:spPr></p:cxnSp>`,
  );
  for (const content of [xml, old]) {
    parts.set(part, content);
    const imported = importParts(parts);
    expect(imported.diagnostics).toEqual([]);
    const e = new Editor(imported.deck);
    const [a, b, line] = e.deck.slides[0]!.elements;
    expect(e.deck.slides[0]!.elements).toHaveLength(3);
    expect(line).toMatchObject({ connections: { start: { elementId: a!.id, side: "right" }, end: { elementId: b!.id, side: "left" } } });
    expect(connectorPathPoints(line as ShapeElement)).toEqual(connectorPathPoints(c));
    expect(
      e.transact({ operations: [{ type: "setElementProps", elementId: b!.id, props: { frame: { ...b!.frame, x: 4000000 } } }] }).ok,
    ).toBe(true);
    expect(lineEndpoints(e.deck.slides[0]!.elements[2] as ShapeElement).end.x).toBe(4000000);
  }
});

it.each([7, 9, 16, 64])("片端だけを接続した縦始まりの%d頂点を、継ぎ目と矢印を増やさず復元する", async (n) => {
  const points = Array.from({ length: n }, (_, i) => ({ x: Math.floor(i / 2) * 40000, y: Math.ceil(i / 2) * 65000 }));
  const end = points.at(-1)!;
  const deck = createEmptyDeck();
  const shape = createShape("c", "line", createFrame(400000, 500000, end.x, end.y), {
    routing: "elbow",
    connectorPath: { width: end.x, height: end.y, axis: "y", points },
    connections: { start: { elementId: "a", side: "bottom" } },
  });
  deck.slides.push(createSlide("s", [createShape("a", "rect", createFrame(0, 0, 800000, 500000)), shape]));
  const bytes = (await exportPptx(deck)).data;
  expect((await exportPptx(deck)).data).toEqual(bytes);
  const reopened = importPptx(bytes);
  expect(reopened.diagnostics).toEqual([]);
  const elements = reopened.deck.slides[0]!.elements;
  expect(elements).toHaveLength(2);
  expect((elements[1] as ShapeElement).connections).toEqual({ start: { elementId: elements[0]!.id, side: "bottom" } });
  expect(connectorPathPoints(elements[1] as ShapeElement)).toEqual(connectorPathPoints(shape));
});

it("接続済みL字の迂回はPPTXを往復した後も元の接続方向に初期化できる", async () => {
  const deck = createEmptyDeck();
  const original = createShape(
    "c",
    "bentConnector2",
    { ...createFrame(1000000, 500000, 1500000, 2500000), rot: 5400000, flipV: true },
    { connections: { start: { elementId: "a", side: "bottom" }, end: { elementId: "b", side: "left" } } },
  );
  deck.slides.push(
    createSlide("s", [
      createShape("a", "rect", createFrame(0, 0, 1000000, 1000000)),
      createShape("b", "rect", createFrame(3000000, 2000000, 1000000, 1000000)),
      original,
    ]),
  );
  const e = new Editor(deck);
  expect(e.transact({ operations: insertConnectorSegmentDetour(original, 0, { x: 0, y: 200000 }) }).ok).toBe(true);
  const imported = importPptx((await exportPptx(e.deck)).data);
  expect(imported.diagnostics).toEqual([]);
  const restored = new Editor(imported.deck);
  expect(restored.deck.slides[0]!.elements).toHaveLength(3);
  const c = restored.deck.slides[0]!.elements[2] as ShapeElement;
  expect(connectorPathPoints(c)).toEqual(connectorPathPoints(e.deck.slides[0]!.elements[2] as ShapeElement));
  expect(restored.transact({ operations: resetConnectorRoute(c, restored.deck) }).ok).toBe(true);
  expect(connectorPathPoints(restored.deck.slides[0]!.elements[2] as ShapeElement)).toEqual(connectorPathPoints(original));
});
