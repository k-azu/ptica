import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { expect, it } from "vitest";
import { visualBounds } from "../../packages/core/src/index.ts";
import { loadDocument, saveDocument } from "../../packages/extension-office/src/document.ts";
import { Editor, validateDeck } from "../../packages/extension-office/src/model.ts";
import { exportPptx, importPptx } from "../../packages/extension-office/src/pptx.ts";
import { layoutCase } from "./layout-case.ts";

const bytes = layoutCase();
const result = importPptx(bytes);
function changed(before: string, after: string) {
  const files = unzipSync(bytes),
    part = "ppt/slides/slide1.xml";
  const xml = strFromU8(files[part]!);
  expect(xml).toContain(before);
  files[part] = strToU8(xml.replace(before, after));
  return importPptx(zipSync(files));
}
function nested(input = result) {
  const outer = input.deck.slides[0]!.elements[0]!;
  if (outer.type !== "group") throw new Error("外側のグループがありません");
  const inner = outer.children[0]!;
  if (inner.type !== "group") throw new Error("内側のグループがありません");
  return { outer, inner, leaf: inner.children[0]! };
}

it("入れ子の子座標原点・一様拡縮・回転・反転を解決する", () => {
  expect(result.diagnostics).toEqual([]);
  expect(validateDeck(result.deck)).toEqual([]);
  const { outer, inner, leaf } = nested();
  expect(outer.frame).toMatchObject({ x: 1000000, y: 1000000, cx: 4000000, cy: 2000000, rot: 5400000, flipH: true });
  expect(inner.frame).toMatchObject({ x: 1500000, y: 1200000, cx: 1000000, cy: 600000, rot: 10800000, flipV: true });
  expect(leaf.frame).toMatchObject({ x: 1700000, y: 1300000, cx: 200000, cy: 100000 });
  const bounds = visualBounds(outer);
  for (const [key, value] of Object.entries({ x: 3600000, y: 2700000, cx: 100000, cy: 200000 }))
    expect(bounds[key as keyof typeof bounds]).toBeCloseTo(value, 5);
});

it("grpFillだけが親の解決済み塗りを継承し、明示値と省略は区別する", () => {
  expect(nested().leaf).toMatchObject({ fill: { kind: "solid", color: { kind: "rgb", value: "FF8080" } } });
  const target = "<a:grpFill/><a:ln>";
  expect(nested(changed(target, "<a:noFill/><a:ln>")).leaf).toMatchObject({ fill: { kind: "none" } });
  expect(nested(changed(target, "<a:ln>")).leaf).toMatchObject({ fill: { kind: "none" } });
  expect(nested(changed(target, '<a:solidFill><a:srgbClr val="00FF00"/></a:solidFill><a:ln>')).leaf).toMatchObject({
    fill: { kind: "solid", color: { value: "00FF00" } },
  });
});

it("非一様拡縮と回転の組み合わせ、およびゼロの子寸法は診断する", () => {
  expect(changed('cx="400" cy="200"', 'cx="800" cy="200"').diagnostics).toMatchObject([
    { code: "approximated-group-transform", action: "approximated" },
  ]);
  const invalid = changed('cx="50" cy="30"', 'cx="0" cy="30"');
  expect(invalid.diagnostics).toMatchObject([{ code: "unsupported-group", action: "missing" }]);
  expect(validateDeck(invalid.deck)).toEqual([]);
});

it("子自身の負の回転と親の回転・反転を合成する", () => {
  const input = changed('<a:xfrm><a:off x="20" y="25"/>', '<a:xfrm rot="-5400000"><a:off x="20" y="25"/>');
  expect(input.diagnostics).toEqual([]);
  expect(nested(input).leaf.frame.rot).toBe(16200000);
  const bounds = visualBounds(nested(input).outer);
  for (const [key, value] of Object.entries({ x: 3550000, y: 2750000, cx: 200000, cy: 100000 }))
    expect(bounds[key as keyof typeof bounds]).toBeCloseTo(value, 5);
});

it("グループの外にあるgrpFillは診断し、無関係なグループの塗りを使わない", () => {
  const input = changed("<a:noFill/><a:ln>", "<a:grpFill/><a:ln>");
  expect(input.diagnostics).toMatchObject([{ code: "unsupported-fill" }]);
  expect(input.deck.slides[0]!.elements.at(-1)).toMatchObject({ fill: { kind: "none" } });
});

it("色変換を塗りへ解決し、グループ内の編集・Undo/Redo・保存・再出力を維持する", () => {
  const fills = result.deck.slides[0]!.elements.slice(1, 7).map((e) => (e.type === "shape" ? e.fill : undefined));
  expect(fills).toEqual(
    ["800000", "FF8080", "808080", "BF4040", "FF0000", "BC8989"].map((value, i) => ({
      kind: "solid",
      color: { kind: "rgb", value, ...(i === 4 ? { alpha: 40000 } : {}) },
    })),
  );
  const editor = new Editor(result.deck),
    original = editor.deck;
  expect(
    editor.transact({ operations: [{ type: "setElementProps", elementId: nested().leaf.id, props: { fill: { kind: "none" } } }] }).ok,
  ).toBe(true);
  expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(original);
  expect(editor.redo()?.ok).toBe(true);
  const loaded = loadDocument(saveDocument(editor.deck, {}));
  expect(loaded.deck).toEqual(editor.deck);
  const exported = exportPptx(loaded.deck);
  expect(exported.diagnostics).toEqual([]);
  expect(importPptx(exported.data).deck.slides).toHaveLength(2);
  expect(layoutCase()).toEqual(bytes);
});
