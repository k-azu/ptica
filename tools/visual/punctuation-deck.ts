// PowerPoint 参照の作成用。欧文と句読点のフォントを分けてPDFの文字境界を保持させる。
// 色だけの変更はpdf.jsのテキスト抽出で結合されるため、和欧混在の条件を独立に検証する。
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type Inline,
  inches,
} from "../../packages/extension-office/src/model.ts";
import type { TextAnchor } from "./anchors.ts";

export const deck = createEmptyDeck();
deck.theme.fonts = { major: { latin: "Courier New", eastAsian: "Yu Gothic" }, minor: { latin: "Courier New", eastAsian: "Yu Gothic" } };
export const images = {};
export const caseIds: string[] = [];
export const anchors: TextAnchor[] = [];
const run = (text: string) => createTextRun(text, { size: 1800 });
const px = (v: number) => Math.round(v * 9525);

for (const align of ["left", "center", "right"] as const) {
  // Courier Newの5文字（72px）と句読点（24px）の合計96pxを挟む幅を使う。
  for (const [name, width] of [
    ["short", 144],
    ["exact", 96],
    ["over", 84],
  ] as const) {
    const slide = createSlide(`${align}-${name}`, []);
    let index = 0;
    for (const [markName, mark] of [
      ["period", "。"],
      ["comma", "、"],
    ] as const) {
      for (const context of ["end", "middle", "break"] as const) {
        const id = `${slide.id}-${markName}-${context}`;
        const x = 48 + (index % 3) * 400;
        const y = 100 + Math.floor(index / 3) * 280;
        const inlines: Inline[] = [run("ABCDE"), createTextRun(mark, { size: 1800, color: { kind: "rgb", value: "C00000" } })];
        if (context === "break") inlines.push({ type: "break", style: run("").style });
        if (context !== "end") inlines.push(run("FGHI"));
        const body = createTextBody([createParagraph(inlines, { align, endStyle: run("").style })], {
          insets: { left: 0, top: 0, right: 0, bottom: 0 },
        });
        slide.elements.push(
          createTextBox(
            `${id}-label`,
            createFrame(px(x), px(y - 40), inches(3.8), px(24)),
            createTextBody([createParagraph([createTextRun(`${id} / ${width}px`, { size: 1000 })])]),
          ),
        );
        slide.elements.push(createTextBox(id, createFrame(px(x), px(y), px(width), px(200)), body));
        caseIds.push(id);
        for (const edge of ["start", "end"] as const) anchors.push({ slideId: slide.id, elementId: id, text: mark, edge });
        index++;
      }
    }
    deck.slides.push(slide);
  }
}
