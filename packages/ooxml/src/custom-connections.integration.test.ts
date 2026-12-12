// 独自要素へつないだコネクタのPPTX出力。変換後の要素が元のIDを引き継げば接続を保ち、
// 引き継がなければ線の位置を保ったまま接続を外し、出力を失敗させずに診断で知らせる。

import { type CustomElementDefinition, Editor, ExtensionRegistry } from "@ptica/extension-office/app-api";
import {
  addConnector,
  type CustomElement,
  createEmptyDeck,
  createFrame,
  createGroup,
  createShape,
  createSlide,
  JsonValue,
} from "@ptica/extension-office/model";
import { exportPptxParts } from "@ptica/extension-office/pptx";
import { describe, expect, it } from "vitest";

const card: CustomElement = {
  type: "custom",
  id: "c",
  name: "独自",
  role: "none",
  description: "",
  frame: createFrame(0, 1000000, 2000000, 1000000),
  extension: "test:card",
  dataVersion: 1,
  data: {},
  references: { assets: {}, elements: {} },
};

function exportWith(toNative: NonNullable<CustomElementDefinition["toNative"]>) {
  const extensions = new ExtensionRegistry({ elements: [{ id: "test:card", version: 1, schema: JsonValue, toNative }] });
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [card, createShape("r", "rect", createFrame(4000000, 1000000, 1000000, 1000000))]));
  const editor = new Editor(deck, { extensions });
  expect(editor.transact({ operations: addConnector(editor.deck, "line", "c", "r") }).ok).toBe(true);
  const result = exportPptxParts(editor.deck, { extensions });
  return { result, xml: result.data.get("ppt/slides/slide1.xml") as string };
}

describe("独自要素へのコネクタのPPTX出力", () => {
  it("変換後の要素が元のIDを引き継げば、接続したまま出力する", () => {
    const { result, xml } = exportWith((element) => [createShape(element.id, "rect", element.frame)]);
    expect(xml).toContain('<a:stCxn id="2" idx="3"/>');
    expect(xml).toContain('<a:endCxn id="3" idx="1"/>');
    expect(result.diagnostics.map((d) => d.code)).not.toContain("custom-connection-detached");
  });

  it("変換後の要素が元のIDを引き継がなければ、線の位置を保って接続を外し、診断で知らせる", () => {
    const { result, xml } = exportWith((element, { allocateId }) => [
      createShape(allocateId("card"), "rect", element.frame),
      createShape(allocateId("card"), "ellipse", element.frame),
    ]);
    expect(xml).not.toContain("<a:stCxn");
    expect(xml).toContain('<a:endCxn id="4" idx="1"/>');
    expect(result.diagnostics.filter((d) => d.code === "custom-connection-detached")).toEqual([
      expect.objectContaining({ severity: "warning", path: ["elements", "line"] }),
    ]);
  });

  it("変換後の要素が元のIDをグループに引き継いだときも、接続を外して出力する", () => {
    const { result, xml } = exportWith((element, { allocateId }) => {
      const group = createGroup(element.id, [createShape(allocateId("card"), "rect", element.frame)]);
      group.frame = { ...element.frame };
      return [group];
    });
    expect(xml).not.toContain("<a:stCxn");
    expect(result.diagnostics.filter((d) => d.code === "custom-connection-detached")).toHaveLength(1);
  });
});
