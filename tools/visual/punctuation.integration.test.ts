import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { validateDeck } from "../../packages/extension-office/src/model.ts";
import { exportPptxParts } from "../../packages/extension-office/src/pptx.ts";
import { compareAnchor } from "./anchors.ts";
import type { PdfTextItem } from "./compare.ts";
import { anchors, caseIds, deck } from "./punctuation-deck.ts";

describe("句読点の参照コーパス", () => {
  it("54条件を有効な文書と編集可能な文字ランとして出力する", () => {
    expect(validateDeck(deck)).toEqual([]);
    expect(new Set(caseIds).size).toBe(54);
    expect(anchors).toHaveLength(108);
    const { data, diagnostics } = exportPptxParts(deck);
    expect(diagnostics).toEqual([]);
    for (let i = 0; i < deck.slides.length; i++) {
      const xml = data.get(`ppt/slides/slide${i + 1}.xml`) as string;
      expect(xml).toContain('val="C00000"');
      expect(xml).toContain("<a:t>。</a:t>");
      expect(xml).toContain("<a:t>、</a:t>");
      expect(xml).toContain("<a:br>");
      expect(xml).not.toContain("<p:pic>");
    }
  });
  it("既存参照で観測した中央揃えの約17pxのずれを検出する", () => {
    const fixture = JSON.parse(readFileSync(new URL("./fixtures/center-punctuation.json", import.meta.url), "utf8")) as {
      reference: PdfTextItem[];
      knownIncorrectWeb: PdfTextItem[];
    };
    for (const text of ["で検証する。", "基づく。"]) {
      const result = compareAnchor(
        fixture.knownIncorrectWeb,
        fixture.reference,
        { slideId: "bullets", elementId: "bullets-b2", text, edge: "end" },
        1,
      );
      expect(result.measured).toBe(true);
      expect(result.passed).toBe(false);
      expect(result.dx!).toBeGreaterThan(17);
      expect(result.dx!).toBeLessThan(18);
    }
  });
});
