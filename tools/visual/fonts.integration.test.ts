import { describe, expect, it } from "vitest";
import { validateDeck } from "../../packages/extension-office/src/model.ts";
import { exportPptxParts } from "../../packages/extension-office/src/pptx.ts";
import * as fidelity from "./fidelity-deck.ts";
import { anchors, caseIds, deck } from "./fonts-deck.ts";
import * as punctuation from "./punctuation-deck.ts";

describe("メイリオ・Meiryo UIの参照コーパス", () => {
  it("元コーパスの内容・寸法を維持し、両フォントで通常条件と句読点を比較する", () => {
    expect(validateDeck(deck)).toEqual([]);
    expect(deck.slides).toHaveLength(30);
    expect(new Set(caseIds).size).toBe(162);
    expect(anchors).toHaveLength(220);
    for (const [name, font] of [
      ["meiryo", "Meiryo"],
      ["meiryo-ui", "Meiryo UI"],
    ] as const) {
      for (const [kind, source] of [
        ["fidelity", fidelity],
        ["punctuation", punctuation],
      ] as const) {
        const prefix = `${name}-${kind}-`;
        for (const originalSlide of source.deck.slides) {
          const slide = deck.slides.find((s) => s.id === prefix + originalSlide.id)!;
          for (const original of originalSlide.elements.filter((el) => source.caseIds.includes(el.id))) {
            const element = slide.elements.find((el) => el.id === prefix + original.id)!;
            expect(element.frame).toEqual(original.frame);
            if (element.type !== "shape" || original.type !== "shape") throw new Error("テキスト図形がありません");
            const restored = structuredClone(element.text!);
            for (const [index, p] of element.text!.paragraphs.entries()) {
              for (const style of [p.endStyle, ...p.inlines.map((inline) => inline.style)]) {
                expect(style.fonts.eastAsian).toEqual({ kind: "name", value: font });
                expect(style.fonts.latin).toEqual({ kind: "name", value: kind === "punctuation" ? "Courier New" : font });
              }
              restored.paragraphs[index]!.endStyle.fonts = original.text!.paragraphs[index]!.endStyle.fonts;
              for (const [i, inline] of restored.paragraphs[index]!.inlines.entries())
                inline.style.fonts = original.text!.paragraphs[index]!.inlines[i]!.style.fonts;
            }
            expect(restored).toEqual(original.text);
          }
        }
      }
    }
    for (const anchor of anchors) {
      expect(deck.slides.find((s) => s.id === anchor.slideId)?.elements.some((el) => el.id === anchor.elementId)).toBe(true);
    }
  });
  it("PPTXに両フォントを明示し、編集可能なテキストとして出力する", () => {
    // Windowsの参照環境で開く資料なので、macOSでの置き換わりは診断しない。
    const { data, diagnostics } = exportPptxParts(deck, { fonts: { targets: ["windows"] } });
    expect(diagnostics).toEqual([]);
    for (const [i, slide] of deck.slides.entries()) {
      const xml = data.get(`ppt/slides/slide${i + 1}.xml`) as string;
      const font = slide.id.startsWith("meiryo-ui-") ? "Meiryo UI" : "Meiryo";
      expect(xml).toContain(`<a:ea typeface="${font}"`);
      expect(xml).toContain(`<a:latin typeface="${slide.id.includes("-punctuation-") ? "Courier New" : font}"`);
      expect(xml).not.toContain("<p:pic>");
    }
    expect(fidelity.deck.theme.fonts.minor.eastAsian).toBe("Yu Gothic");
    expect(punctuation.deck.theme.fonts.minor.eastAsian).toBe("Yu Gothic");
  });
});
