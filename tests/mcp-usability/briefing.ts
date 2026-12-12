// Grade a new briefing page by the editable objects and template geometry visible to its author.
import { isDeepStrictEqual } from "node:util";
import { createDeck, type Deck, points, type SlideElement } from "@ptica/extension-office/model";
import { type Language, phrases } from "./language.ts";
export const briefingRequest = {
  en: "Append a slide titled “Service handover” using the existing “Briefing” layout and its title placeholder. In the body area put two separate, equally wide, side-by-side editable text boxes. The left should read “Owner” then “Service desk” on the next line, and the right “Deadline” then “Friday”. Keep the existing pages and template unchanged.",
  ja: "既存の「Briefing」レイアウトとそのタイトルのプレースホルダーを使って、「サービスの引き継ぎ」というタイトルのスライドを末尾に追加してください。本文の領域には、同じ幅で左右に並んだ、編集できる2つのテキストボックスを別々に置いてください。左は「担当」、次の行に「サービスデスク」、右は「期限」、次の行に「金曜日」とします。既存のページとテンプレートは変えないでください。",
};
export function addBriefingTemplate(deck: Deck) {
  const standard = createDeck();
  const layout = standard.masterLayouts![0]!;
  layout.name = "Briefing";
  const body = layout.elements.find((el) => el.placeholder?.kind === "body")!;
  Object.assign(body.frame, { x: points(83), y: points(154), cx: points(540), cy: points(190) });
  deck.masters = standard.masters!;
  deck.masterLayouts = standard.masterLayouts!;
  deck.defaultMasterLayoutId = standard.defaultMasterLayoutId!;
}
function lines(el: SlideElement) {
  return el.type === "shape" && el.text
    ? el.text.paragraphs.map((p) => p.inlines.map((i) => (i.type === "text" ? i.text : "\n")).join("")).join("\n")
    : "";
}
export function gradeBriefing(before: Deck, after: Deck, language: Language = "en"): string[] {
  const words = phrases[language];
  const slide = after.slides.at(-1);
  if (
    !slide ||
    after.slides.length !== before.slides.length + 1 ||
    !isDeepStrictEqual({ ...after, slides: after.slides.slice(0, -1) }, before)
  )
    return ["Append one page and preserve existing pages and the template."];
  if (slide.hidden) return ["The new briefing slide must be visible during the presentation."];
  const layout = before.masterLayouts!.find((l) => l.name === "Briefing")!;
  const templateTitle = layout.elements.find((e) => e.placeholder?.kind === "title")!;
  const title = slide.elements.find((e) => e.placeholder?.kind === "title");
  if (
    slide.masterLayoutId !== layout.id ||
    !title ||
    title.placeholder?.sourceId !== templateTitle.id ||
    !isDeepStrictEqual(title.frame, templateTitle.frame) ||
    lines(title) !== words.briefingTitle
  )
    return ["Use the Briefing title placeholder with its inherited position."];
  const region = layout.elements.find((e) => e.placeholder?.kind === "body")!.frame;
  const left = slide.elements.find((e) => lines(e) === words.briefingLeft);
  const right = slide.elements.find((e) => lines(e) === words.briefingRight);
  if (!left || !right) return ["Both editable sections must have the requested text and line breaks."];
  if (slide.elements.some((e) => e !== left && e !== right && e !== title && !(e.placeholder && !lines(e))))
    return ["The page has extra content."];
  const a = left.frame,
    b = right.frame,
    tolerance = points(1);
  const issues: string[] = [];
  for (const [side, f] of [
    ["Left", a],
    ["Right", b],
  ] as const) {
    if (f.cx <= 0 || f.cy <= 0) issues.push(`${side} section has no usable area.`);
    if (f.x < region.x - tolerance || f.x + f.cx > region.x + region.cx + tolerance)
      issues.push(`${side} section exceeds the template body horizontally.`);
    if (f.y < region.y - tolerance || f.y + f.cy > region.y + region.cy + tolerance)
      issues.push(`${side} section exceeds the template body vertically.`);
  }
  if (a.x + a.cx > b.x) issues.push("Sections overlap or are in the wrong order.");
  if (Math.abs(a.cx - b.cx) > tolerance) issues.push("Section widths differ.");
  if (Math.abs(a.y - b.y) > tolerance) issues.push("Section tops are misaligned.");
  return issues;
}
