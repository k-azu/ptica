// 既存コーパスと同じ内容・寸法を使い、フォントだけを変えて差を切り分ける。
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createTextBody,
  createTextBox,
  createTextRun,
  inches,
} from "@ptica/extension-office/model";
import type { TextAnchor } from "./anchors.ts";
import * as fidelity from "./fidelity-deck.ts";
import type { KnownDifference } from "./known-differences.ts";
import * as punctuation from "./punctuation-deck.ts";

export const deck = createEmptyDeck();
deck.theme.fonts = { major: { latin: "Meiryo", eastAsian: "Meiryo" }, minor: { latin: "Meiryo", eastAsian: "Meiryo" } };
export const images = {};
export const caseIds: string[] = [];
export const anchors: TextAnchor[] = [];
export const requiredFonts = ["Meiryo", "Meiryo UI", "Courier New"];

for (const [name, font] of [
  ["meiryo", "Meiryo"],
  ["meiryo-ui", "Meiryo UI"],
] as const) {
  for (const [kind, source] of [
    ["fidelity", fidelity],
    ["punctuation", punctuation],
  ] as const) {
    const prefix = `${name}-${kind}-`;
    for (const slide of structuredClone(source.deck.slides)) {
      slide.id = prefix + slide.id;
      for (const element of slide.elements) {
        element.id = prefix + element.id;
        if (element.type !== "shape" || !element.text) throw new Error("フォント比較の元デッキはテキスト図形のみを想定しています");
        for (const paragraph of element.text.paragraphs) {
          for (const style of [paragraph.endStyle, ...paragraph.inlines.map((inline) => inline.style)]) {
            // 句読点専用条件は欧文を固定し、PDFで句読点の境界を直接取得できるようにする。
            // 通常条件は欧文も対象フォントに揃え、和欧混在・カーニングも比較する。
            style.fonts = {
              latin: { kind: "name", value: kind === "punctuation" ? "Courier New" : font },
              eastAsian: { kind: "name", value: font },
            };
          }
        }
        // 元の条件名に残るフォント名を置き換え、PowerPoint上でも対象を判別できるようにする。
        if (element.id.endsWith("-title")) {
          const first = element.text.paragraphs[0]!.inlines[0]!;
          if (first.type === "text") first.text = `${font} / ${first.text}`;
        }
        if (!source.caseIds.includes(element.id.slice(prefix.length))) {
          for (const paragraph of element.text.paragraphs)
            for (const inline of paragraph.inlines) if (inline.type === "text") inline.text = inline.text.replace(/Calibri|Arial/g, font);
        }
      }
      if (kind === "punctuation") {
        const title = createTextRun(`${font} / ${slide.id.slice(prefix.length)}`, {
          size: 1800,
          fonts: { latin: { kind: "name", value: font }, eastAsian: { kind: "name", value: font } },
        });
        slide.elements.push(
          createTextBox(
            `${slide.id}-title`,
            createFrame(inches(0.5), inches(0.15), inches(12), inches(0.4)),
            createTextBody([createParagraph([title], { endStyle: title.style })]),
          ),
        );
      }
      deck.slides.push(slide);
    }
    caseIds.push(...source.caseIds.map((id) => prefix + id));
    anchors.push(
      ...source.anchors.map((anchor) => ({ ...anchor, slideId: prefix + anchor.slideId, elementId: prefix + anchor.elementId })),
    );
  }
}

export const knownDifferences: KnownDifference[] = [
  {
    slideId: "meiryo-fidelity-font-size",
    elementId: "meiryo-fidelity-font-size-b1",
    kind: "pixels",
    atMost: 0.0134,
    reason: fidelity.DENSE_TEXT,
  },
  {
    slideId: "meiryo-fidelity-font-size",
    elementId: "meiryo-fidelity-font-size-b3",
    kind: "pixels",
    atMost: 0.0243,
    reason: fidelity.DENSE_TEXT,
  },
  {
    slideId: "meiryo-fidelity-bullets",
    elementId: "meiryo-fidelity-bullets-b1",
    kind: "drawing",
    atMost: 349,
    reason: fidelity.NUMBERED_LINE_BREAK,
  },
  {
    slideId: "meiryo-fidelity-bullets",
    elementId: "meiryo-fidelity-bullets-b1",
    kind: "line-breaks",
    atMost: 4,
    reason: fidelity.NUMBERED_LINE_BREAK,
  },
  {
    slideId: "meiryo-ui-fidelity-font-size",
    elementId: "meiryo-ui-fidelity-font-size-b1",
    kind: "pixels",
    atMost: 0.0147,
    reason: fidelity.DENSE_TEXT,
  },
  {
    slideId: "meiryo-ui-fidelity-font-size",
    elementId: "meiryo-ui-fidelity-font-size-b3",
    kind: "pixels",
    atMost: 0.0255,
    reason: fidelity.DENSE_TEXT,
  },
  {
    slideId: "meiryo-ui-fidelity-bullets",
    elementId: "meiryo-ui-fidelity-bullets-b3",
    kind: "drawing",
    atMost: 14,
    reason: "In a justified line Ptica widens the gaps between Japanese and Latin text, and PowerPoint does not.",
  },
];
