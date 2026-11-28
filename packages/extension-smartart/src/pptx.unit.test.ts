import assert from "node:assert/strict";
import type { GroupElement } from "@ptica/core/engine";
import { readSmartArt } from "@ptica/extension-smartart";
import { expect, it } from "vitest";
import { smartArtDeck } from "../../ooxml/examples/smartart-deck.ts";
import { readSmartArtCompositeLayout } from "./read-smartart.ts";
import { smartArtXml } from "./write-smartart.ts";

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
