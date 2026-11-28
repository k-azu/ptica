import { expect, it } from "vitest";
import { loadDocument, saveDocument } from "../../packages/extension-office/src/document.ts";
import type { Deck } from "../../packages/extension-office/src/model.ts";
import { exportPptx, importPptx } from "../../packages/extension-office/src/pptx.ts";
import { deck as basic, images } from "../../packages/ooxml/examples/sample-deck.ts";
import { deck as fidelity } from "../visual/fidelity-deck.ts";

function resolved(value: unknown, deck: Deck, key = ""): unknown {
  if (Array.isArray(value)) return value.map((v) => resolved(v, deck, key));
  if (value !== null && typeof value === "object") {
    const object = value as Record<string, unknown>;
    if (object.kind === "theme") {
      const name = object.value as string;
      if (name === "major" || name === "minor")
        return { kind: "name", value: deck.theme.fonts[name][key === "eastAsian" ? "eastAsian" : "latin"] };
      return { ...object, kind: "rgb", value: deck.theme.colors[name as keyof Deck["theme"]["colors"]] };
    }
    return Object.fromEntries(
      Object.entries(object)
        .filter(([key]) => key !== "id" && key !== "masterLayoutId")
        .map(([key, v]) => [key, resolved(v, deck, key)]),
    );
  }
  return value;
}
it("fidelity資料の全要素で位置・段落・文字書式を元データと照合する", () => {
  const result = importPptx(exportPptx(fidelity).data);
  expect(result.diagnostics).toEqual([]);
  expect(resolved(result.deck.slides, result.deck)).toEqual(resolved(fidelity.slides, fidelity));
});
it("取り込んだ画像を含む文書を保存・再読込できる", () => {
  const result = importPptx(exportPptx(basic, { resolveAsset: (a) => images[a.id]! }).data);
  const loaded = loadDocument(saveDocument(result.deck, result.images));
  expect(loaded.deck).toEqual(result.deck);
  expect(Object.values(loaded.images)).toEqual(Object.values(result.images));
});
