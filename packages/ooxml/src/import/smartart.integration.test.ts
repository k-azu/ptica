import { insertText } from "@ptica/core/engine";
import { createEmptyDeck, createSlide, Editor, validateDeck } from "@ptica/extension-office/model";
import { strToU8, zipSync } from "fflate";
import { expect, it } from "vitest";
import { exportPptx, exportPptxParts, importPptx } from "../../../../tests/fixtures/office-sdk.ts";
import { DIAGRAM_DRAWING_NS, DIAGRAM_NS } from "./smartart.ts";
import { NS } from "./xml.ts";

async function fixture(change: (parts: Record<string, string | Uint8Array>) => void = () => {}) {
  const deck = createEmptyDeck();
  deck.slides = [createSlide("s")];
  const parts = Object.fromEntries((await exportPptxParts(deck)).data);
  const relation = (id: string, type: string, target: string) => `<Relationship Id="${id}" Type="${type}" Target="${target}"/>`;
  const graph = (n: number) =>
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${n}" name="図${n}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${n * 1000000}" y="200000"/><a:ext cx="1000000" cy="1000000"/></p:xfrm><a:graphic><a:graphicData uri="${DIAGRAM_NS}"><dgm:relIds r:dm="model${n}"/></a:graphicData></a:graphic></p:graphicFrame>`;
  parts["ppt/slides/slide1.xml"] =
    `<p:sld xmlns:p="${NS.presentation}" xmlns:a="${NS.drawing}" xmlns:dgm="${DIAGRAM_NS}" xmlns:r="${NS.relationships}"><p:cSld><p:spTree>${graph(1)}${graph(2)}</p:spTree></p:cSld></p:sld>`;
  for (const n of [1, 2]) {
    parts["ppt/slides/_rels/slide1.xml.rels"] = (parts["ppt/slides/_rels/slide1.xml.rels"] as string).replace(
      "</Relationships>",
      relation(`model${n}`, `${NS.relationships}/diagramData`, `../diagrams/data${n}.xml`) +
        relation(`drawing${n}`, "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing", `../diagrams/drawing${n}.xml`) +
        "</Relationships>",
    );
    parts[`ppt/diagrams/data${n}.xml`] =
      `<dgm:dataModel xmlns:dgm="${DIAGRAM_NS}" xmlns:a="${NS.drawing}" xmlns:dsp="${DIAGRAM_DRAWING_NS}"><dgm:extLst><a:ext uri="${DIAGRAM_DRAWING_NS}"><dsp:dataModelExt relId="drawing${n}"/></a:ext></dgm:extLst></dgm:dataModel>`;
    parts[`ppt/diagrams/drawing${n}.xml`] =
      `<dsp:drawing xmlns:dsp="${DIAGRAM_DRAWING_NS}" xmlns:a="${NS.drawing}"><dsp:spTree><dsp:nvGrpSpPr/><dsp:grpSpPr/><dsp:sp modelId="${n}"><dsp:nvSpPr><dsp:cNvPr id="0" name="図形"/><dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr><a:xfrm><a:off x="10000" y="20000"/><a:ext cx="800000" cy="600000"/></a:xfrm><a:prstGeom prst="roundRect"/><a:solidFill><a:srgbClr val="123456"/></a:solidFill></dsp:spPr><dsp:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1800"/><a:t>本文${n}</a:t></a:r></a:p></dsp:txBody><dsp:txXfrm><a:off x="50000" y="60000"/><a:ext cx="700000" cy="500000"/></dsp:txXfrm></dsp:sp></dsp:spTree></dsp:drawing>`;
    for (const [name, type] of [
      [`data${n}.xml`, "application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml"],
      [`drawing${n}.xml`, "application/vnd.ms-office.drawingml.diagramDrawing+xml"],
    ])
      parts["[Content_Types].xml"] = (parts["[Content_Types].xml"] as string).replace(
        "</Types>",
        `<Override PartName="/ppt/diagrams/${name}" ContentType="${type}"/></Types>`,
      );
  }
  change(parts);
  return zipSync(Object.fromEntries(Object.entries(parts).map(([k, v]) => [k, typeof v === "string" ? strToU8(v) : v])));
}

it("複数SmartArtの参照・位置・本文を区別し、通常図形として編集・Undo・再出力できる", async () => {
  const result = importPptx(await fixture());
  expect(validateDeck(result.deck)).toEqual([]);
  for (const [i, el] of result.deck.slides[0]!.elements.entries()) {
    expect(el.type).toBe("group");
    if (el.type !== "group") throw new Error("グループがありません");
    expect(el.children).toHaveLength(2);
    expect(el.children[0]).toMatchObject({
      type: "shape",
      geometry: "roundRect",
      frame: { x: (i + 1) * 1000000 + 10000, y: 220000 },
      fill: { kind: "solid", color: { kind: "rgb", value: "123456" } },
    });
    const body = el.children[1]!;
    expect(body).toMatchObject({
      type: "shape",
      textBox: true,
      frame: { x: (i + 1) * 1000000 + 50000, y: 260000 },
      text: { insets: { left: 0, top: 0, right: 0, bottom: 0 }, paragraphs: [{ inlines: [{ text: `本文${i + 1}` }] }] },
    });
    const editor = new Editor(result.deck);
    expect(editor.transact({ operations: [{ type: "setElementProps", elementId: body.id, props: { name: "編集" } }] }).ok).toBe(true);
    expect(editor.undo()?.ok).toBe(true);
    expect(editor.deck).toEqual(result.deck);
    expect(editor.transact({ operations: insertText(editor.deck, { elementId: body.id }, 0, "編集した") }).ok).toBe(true);
    expect(JSON.stringify(importPptx((await exportPptx(editor.deck)).data).deck.slides)).toContain(`編集した本文${i + 1}`);
    expect(editor.undo()?.ok).toBe(true);
    expect(editor.deck).toEqual(result.deck);
  }
  expect(result.diagnostics.some((d) => d.code === "unsupported-smartart-layout")).toBe(true);
  const back = importPptx((await exportPptx(result.deck)).data);
  expect(JSON.stringify(back.deck.slides)).toContain("本文1");
  expect(JSON.stringify(back.deck.slides)).toContain("本文2");
});

it("names the SmartArt frame on the slide part, not the last shape of its saved drawing", async () => {
  const { deck, diagnostics } = importPptx(await fixture());
  expect(diagnostics.filter((d) => d.code === "unsupported-smartart-layout")).toEqual([
    expect.objectContaining({
      source: { part: "ppt/slides/slide1.xml", slideNumber: 1, elementId: deck.slides[0]!.elements[0]!.id },
      count: 2,
    }),
  ]);
});

it("描画参照が欠けても他のSmartArtで代用せず、欠落の診断と枠を残す", async () => {
  const result = importPptx(
    await fixture((parts) => {
      parts["ppt/diagrams/data1.xml"] = (parts["ppt/diagrams/data1.xml"] as string).replace("drawing1", "absent");
    }),
  );
  expect(result.deck.slides[0]!.elements[0]!.type).toBe("shape");
  expect(result.deck.slides[0]!.elements[1]!.type).toBe("group");
  expect(result.diagnostics).toContainEqual(expect.objectContaining({ code: "unsupported-smartart", action: "missing" }));
});

it("SmartArtの展開も要素数と文字数の上限に含める", async () => {
  const data = await fixture();
  expect(() => importPptx(data, { limits: { elements: 3 } })).toThrow(/exceeds the limit/);
  expect(() => importPptx(data, { limits: { textCharacters: 2 } })).toThrow(/exceeds the limit/);
});

it("保存済みの文字矩形に明示した余白を失わない", async () => {
  const result = importPptx(
    await fixture((parts) => {
      parts["ppt/diagrams/drawing1.xml"] = String(parts["ppt/diagrams/drawing1.xml"]).replace(
        "<a:bodyPr/>",
        '<a:bodyPr lIns="2500" tIns="3500" rIns="4500" bIns="5500"/>',
      );
    }),
  );
  const group = result.deck.slides[0]!.elements[0]!;
  expect(group.type === "group" && group.children[1]).toMatchObject({
    text: { insets: { left: 2500, top: 3500, right: 4500, bottom: 5500 } },
  });
});

it("保存済み描画はスライドの文字色を継承せずfontRefを使い、部品内の関係も解決する", async () => {
  const result = importPptx(
    await fixture((parts) => {
      parts["ppt/diagrams/_rels/data1.xml.rels"] =
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="drawing1" Type="http://schemas.microsoft.com/office/2007/relationships/diagramDrawing" Target="drawing1.xml"/></Relationships>`;
      parts["ppt/slides/_rels/slide1.xml.rels"] = (parts["ppt/slides/_rels/slide1.xml.rels"] as string).replace(
        /<Relationship Id="drawing1"[^>]*\/>/,
        "",
      );
      parts["ppt/diagrams/drawing1.xml"] = (parts["ppt/diagrams/drawing1.xml"] as string).replace(
        "<dsp:txBody>",
        `<dsp:style><a:fontRef idx="minor"><a:srgbClr val="FFFFFF"/></a:fontRef></dsp:style><dsp:txBody>`,
      );
    }),
  );
  const group = result.deck.slides[0]!.elements[0]!;
  if (group.type !== "group") throw new Error("図がありません");
  expect(group.children[1]).toMatchObject({
    text: { paragraphs: [{ inlines: [{ style: { color: { kind: "rgb", value: "FFFFFF" } } }] }] },
  });
});

it("保存済み描画のルートの子座標変換を適用する", async () => {
  const result = importPptx(
    await fixture((parts) => {
      parts["ppt/diagrams/drawing1.xml"] = (parts["ppt/diagrams/drawing1.xml"] as string).replace(
        "<dsp:grpSpPr/>",
        `<dsp:grpSpPr><a:xfrm><a:off x="100000" y="200000"/><a:ext cx="2000000" cy="3000000"/><a:chOff x="10000" y="20000"/><a:chExt cx="1000000" cy="1000000"/></a:xfrm></dsp:grpSpPr>`,
      );
    }),
  );
  const group = result.deck.slides[0]!.elements[0]!;
  if (group.type !== "group" || group.children[0]?.type !== "group") throw new Error("図がありません");
  expect(group.children[0].children[0]).toMatchObject({ frame: { x: 1100000, y: 400000, cx: 1600000, cy: 1800000 } });
});

it.each(["external", "wrong-type", "missing-part"])("不正な描画参照（%s）を読み込まない", async (mode) => {
  const result = importPptx(
    await fixture((parts) => {
      const path = "ppt/slides/_rels/slide1.xml.rels";
      if (mode === "missing-part") delete parts["ppt/diagrams/drawing1.xml"];
      else
        parts[path] = (parts[path] as string)
          .replace('Id="drawing1"', mode === "external" ? 'Id="drawing1" TargetMode="External"' : 'Id="drawing1"')
          .replace(mode === "wrong-type" ? "2007/relationships/diagramDrawing" : "not-present", "2007/relationships/unknown");
    }),
  );
  expect(result.diagnostics).toContainEqual(expect.objectContaining({ code: "unsupported-smartart", action: "missing" }));
});

it("入力枠に置かれたSmartArtも本文と描画を保持し、通常グループとして取り込む", async () => {
  const result = importPptx(
    await fixture((parts) => {
      const path = "ppt/slides/slide1.xml";
      parts[path] = (parts[path] as string).replace("<p:nvPr/>", '<p:nvPr><p:ph idx="1"/></p:nvPr>');
    }),
  );
  expect(validateDeck(result.deck)).toEqual([]);
  const group = result.deck.slides[0]!.elements[0]!;
  expect(group.type).toBe("group");
  expect(group).not.toHaveProperty("placeholder");
  expect(JSON.stringify(group)).toContain("本文1");
  expect(result.diagnostics).toContainEqual(expect.objectContaining({ code: "unsupported-smartart-placeholder" }));
  expect(JSON.stringify(importPptx((await exportPptx(result.deck)).data).deck.slides)).toContain("本文1");
});
