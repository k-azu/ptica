// What to call an element where the UI has to tell it from others, such as in a list of problems.
import type { SlideElement, TextBody } from "@ptica/core/app-api";

/** The kind of an element, in the words of the panel, such as 図形 or グラフ. */
export type NameOf = (element: SlideElement) => string;

export function plainText(body: TextBody | null | undefined): string {
  if (!body) return "";
  return body.paragraphs
    .map((paragraph) => paragraph.inlines.map((inline) => (inline.type === "text" ? inline.text : "")).join(""))
    .join("\n")
    .trim();
}

/** The text bodies of an element: a shape's text, the cells of a table, the named texts of a custom element. */
export function bodiesOf(element: SlideElement): TextBody[] {
  if (element.type === "table") return element.cells.map((cell) => cell.text);
  if (element.type === "custom") return Object.values(element.textSlots ?? {});
  return "text" in element && element.text ? [element.text] : [];
}

/** The text in an element. A table joins the text of its cells. */
export function elementText(element: SlideElement): string {
  return bodiesOf(element)
    .map((body) => plainText(body))
    .join(" ");
}

export function shorten(text: string, limit = 60): string {
  const line = text.replace(/\s+/g, " ").trim();
  return line.length > limit ? `${line.slice(0, limit)}…` : line;
}

/** An element that was made here is named after its ID, such as Shape 3f2a, which says nothing to a person. */
const isGenerated = ({ name, id }: SlideElement) => name.endsWith(` ${id}`) && /^[A-Za-z]+$/.test(name.slice(0, -id.length - 1));

/** The kind of an element with what tells it from the others: its text, or the name that someone gave it. */
export function elementTitle(kind: string, element: SlideElement): string {
  const own = shorten(elementText(element), 20) || (isGenerated(element) ? "" : element.name);
  return own && own !== kind ? `${kind}「${own}」` : kind;
}
