import assert from "node:assert/strict";
import type { GroupElement } from "@ptica/core/engine";
import { readSmartArt } from "@ptica/extension-smartart";
import { expect, it } from "vitest";
import { smartArtDeck } from "../../ooxml/examples/smartart-deck.ts";
import { readSmartArtCompositeLayout } from "./read-smartart.ts";
import { smartArtParts, smartArtXml } from "./write-smartart.ts";

it("未知のレイアウトや条件を既知の配置に置き換えず、補助XMLの名前空間と属性を保持する", () => {
  const group = smartArtDeck().slides[0]!.elements[0] as GroupElement;
  const layout = structuredClone(readSmartArt(group)!.source.layout);
  layout.attributes.uniqueId = "urn:future:layout";
  expect(readSmartArtCompositeLayout(layout)).toBeUndefined();
  const conditional = structuredClone(readSmartArt(group)!.source.layout);
  const root = conditional.children.find((n) => typeof n !== "string" && n.name === "layoutNode");
  assert.ok(root && typeof root !== "string");
  const choose = root.children.find((n) => typeof n !== "string" && n.name === "choose");
  assert.ok(choose && typeof choose !== "string");
  const branch = choose.children.find((n) => typeof n !== "string" && n.name === "if");
  assert.ok(branch && typeof branch !== "string");
  branch.attributes.axis = "self";
  expect(readSmartArtCompositeLayout(conditional)).toBeUndefined();
  expect(
    smartArtXml({ name: "root", namespace: "urn:test:one", attributes: { "{urn:test:two}key": 'a"&' }, children: ["<text>"] }),
  ).toContain('ns6:key="a&quot;&amp;"');
  expect(() => smartArtXml({ name: 'bad"', namespace: "", attributes: {}, children: [] })).toThrow(/XML name/);
});

it("serializes namespaced attributes on SmartArt points without duplicating xmlns and handles line shapes cleanly", () => {
  const group = structuredClone(smartArtDeck().slides[0]!.elements[0] as GroupElement);
  const art = readSmartArt(group)!;
  const ptLst = art.source.data.children.find((n) => typeof n !== "string" && n.name === "ptLst");
  assert.ok(ptLst && typeof ptLst !== "string");
  const nodePt = ptLst.children.find((n) => typeof n !== "string" && n.attributes.modelId === art.nodes[0]!.modelId);
  assert.ok(nodePt && typeof nodePt !== "string");
  nodePt.attributes["{urn:example:ext}customAttr"] = "ok";
  (group.binding!.data as Record<string, unknown>).source = art.source;

  const parts = smartArtParts(
    group,
    {
      shape: () =>
        '<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="2" name="Line"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr><a:prstGeom prst="line"><a:avLst/></a:prstGeom></p:spPr></p:cxnSp>',
      text: () => "<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr/></a:p></p:txBody>",
    },
    "rId1",
  );
  expect(parts.data).not.toContain("{urn:example:ext}");
  expect(parts.data).toContain('xmlns:ns5="urn:example:ext"');
  expect(parts.data).toContain('ns5:customAttr="ok"');
  // Child elements like <dgm:prSet> should not repeat xmlns:dgm declarations from the root.
  expect(parts.data.match(/xmlns:dgm=/g)?.length).toBe(1);
  // Line geometry shapes (<p:cxnSp>) still emit valid <dsp:sp modelId="..."> elements with <dsp:txXfrm>.
  expect(parts.drawing).toContain(`<dsp:sp modelId="${art.nodes[0]!.shapePresentationId}">`);
  expect(parts.drawing).toContain("<dsp:txXfrm");
  expect(parts.drawing).not.toContain("<dsp:cxnSp");
});
