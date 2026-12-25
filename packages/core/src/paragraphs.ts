// The text of paragraphs, for the commands of this package.
import type { Paragraph, TextStyle } from "./drawing-view.ts";

/** The text of a paragraph. A line break is one character, as in the positions of a text body. */
export const paragraphText = (p: Paragraph) => p.inlines.map((inline) => (inline.type === "text" ? inline.text : "\n")).join("");

/** A paragraph for each line, with the format of `base`. A numbered list goes on through them. */
export function toParagraphs(text: string, base: Paragraph, style: TextStyle): Paragraph[] {
  return text.split(/\r\n|\r|\n/).map((line, index) => ({
    ...base,
    ...(index && base.bullet.kind === "number" ? { bullet: { ...base.bullet, restart: false } } : {}),
    inlines: line ? [{ type: "text", text: line, style }] : [],
    endStyle: style,
  }));
}
