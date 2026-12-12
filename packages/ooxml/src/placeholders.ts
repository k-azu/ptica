// 要素の役割（role）を、PowerPointのプレースホルダーとレイアウトに対応させる。
//
// スライドの図形は位置・書式を明示して書くので、レイアウトとマスターのプレースホルダーは
// PowerPointが種類を認識し、「リセット」やレイアウトの変更で使う位置を与えるためだけにある。
import type { Diagnostic, Slide, SlideElement } from "@ptica/core/engine";
import { attrs, PML_NS, XML_DECL } from "./xml.ts";

/** 出力するレイアウトの種類。値は sldLayout の type 属性。 */
export type LayoutKind = "blank" | "title" | "obj" | "titleOnly";

/** レイアウトの出力順。使われたものだけを、この順に layout1, layout2, … とする。 */
export const LAYOUT_ORDER: readonly LayoutKind[] = ["blank", "title", "obj", "titleOnly"];

const LAYOUT_NAME: Record<LayoutKind, string> = {
  blank: "Blank",
  title: "Title Slide",
  obj: "Title and Content",
  titleOnly: "Title Only",
};

/** フッターと日付の入力枠。idxはPowerPointの既定のレイアウトと同じ。 */
export const FOOTER_PLACEHOLDERS = {
  date: '<p:ph type="dt" sz="half" idx="10"/>',
  footer: '<p:ph type="ftr" sz="quarter" idx="11"/>',
} as const;
export type FooterKind = keyof typeof FOOTER_PLACEHOLDERS;

/** スライドで使っているフッターの種類。 */
export function footerKinds(slides: Slide[]): FooterKind[] {
  return (["date", "footer"] as const).filter((kind) => slides.some((s) => s.elements.some((el) => el.placeholder?.kind === kind)));
}

export interface SlidePlaceholders {
  layout: LayoutKind;
  /** 要素IDから、その要素の `<p:ph>`。 */
  placeholders: Map<string, string>;
}

/**
 * スライドの役割から、レイアウトとプレースホルダーを決める。
 * プレースホルダーにするのはスライド直下の、文字を持てる図形（線以外）だけ。PowerPointのプレースホルダーはグループに入れられない。
 * タイトルとサブタイトルは最初の1つだけ、本文は出現順に idx を振る。
 */
export function planPlaceholders(slide: Slide, path: (string | number)[], diagnostics: Diagnostic[]): SlidePlaceholders {
  const placeholders = new Map<string, string>();
  const eligible = (el: SlideElement) => el.type === "shape" && !el.pageNumber && el.geometry !== "line" && el.text !== null;
  const roles = (role: SlideElement["role"]) => slide.elements.filter((el) => el.role === role && eligible(el));
  const title = roles("title")[0];
  const subtitle = roles("subtitle")[0];
  const bodies = roles("body");
  const layout: LayoutKind = subtitle ? "title" : bodies.length ? "obj" : title ? "titleOnly" : "blank";

  if (title) placeholders.set(title.id, `<p:ph${attrs({ type: layout === "title" ? "ctrTitle" : "title" })}/>`);
  if (subtitle) placeholders.set(subtitle.id, '<p:ph type="subTitle" idx="1"/>');
  // サブタイトルが idx 1 を使うときは、本文は 2 から振る。
  const firstBody = subtitle ? 2 : 1;
  for (const [i, body] of bodies.entries()) placeholders.set(body.id, `<p:ph${attrs({ type: "body", idx: firstBody + i })}/>`);

  for (const [kind, ph] of Object.entries(FOOTER_PLACEHOLDERS)) {
    const slot = slide.elements.find((el) => el.placeholder?.kind === kind);
    if (slot) placeholders.set(slot.id, ph);
  }

  const visit = (elements: SlideElement[], prefix: (string | number)[], nested: boolean) => {
    for (const [i, el] of elements.entries()) {
      const elementPath = [...prefix, i];
      if (el.role !== "none" && !placeholders.has(el.id)) {
        diagnostics.push({
          severity: "warning",
          code: "role-not-exported",
          message: nested
            ? "Roles of elements in a group are not exported as placeholders."
            : eligible(el)
              ? "Only one placeholder per role is exported. Later ones are exported as ordinary shapes."
              : "Roles of elements other than shapes with text are not exported as placeholders.",
          path: [...elementPath, "role"],
        });
      }
      if (el.type === "group") visit(el.children, [...elementPath, "children"], true);
    }
  };
  visit(slide.elements, [...path, "elements"], false);
  return { layout, placeholders };
}

interface Box {
  x: number;
  y: number;
  cx: number;
  cy: number;
}

/** PowerPointの16:9の既定レイアウトの位置を、スライド寸法に合わせて拡大縮小する。 */
function box(size: { cx: number; cy: number }, x: number, y: number, cx: number, cy: number): Box {
  const sx = size.cx / 12192000,
    sy = size.cy / 6858000;
  return { x: Math.round(x * sx), y: Math.round(y * sy), cx: Math.round(cx * sx), cy: Math.round(cy * sy) };
}

/**
 * A placeholder of the generated master or layout. Like PowerPoint, it names rect geometry: import reads a placeholder
 * without geometry in its inheritance chain as a text box, and the master exported from the imported document has it.
 */
function placeholderShape(id: number, name: string, ph: string, b: Box, lang: string): string {
  return (
    `<p:sp><p:nvSpPr><p:cNvPr${attrs({ id, name })}/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr>${ph}</p:nvPr></p:nvSpPr>` +
    `<p:spPr><a:xfrm><a:off${attrs({ x: b.x, y: b.y })}/><a:ext${attrs({ cx: b.cx, cy: b.cy })}/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>` +
    `<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr${attrs({ lang })}/></a:p></p:txBody></p:sp>`
  );
}

/** 原本のフッターと日付の枠。位置はPowerPointの16:9の既定。 */
export function footerPlaceholders(kinds: readonly FooterKind[], size: { cx: number; cy: number }, lang: string): string {
  return kinds
    .map((kind) =>
      kind === "date"
        ? placeholderShape(10, "Date Placeholder", FOOTER_PLACEHOLDERS.date, box(size, 838200, 6356350, 2743200, 365125), lang)
        : placeholderShape(11, "Footer Placeholder", FOOTER_PLACEHOLDERS.footer, box(size, 4038600, 6356350, 4114800, 365125), lang),
    )
    .join("");
}

/** レイアウトのプレースホルダー（図形の XML）。 */
export function layoutPlaceholders(kind: LayoutKind, size: { cx: number; cy: number }, lang: string): string {
  switch (kind) {
    case "blank":
      return "";
    case "title":
      return (
        placeholderShape(2, "Title 1", '<p:ph type="ctrTitle"/>', box(size, 1524000, 1122363, 9144000, 2387600), lang) +
        placeholderShape(3, "Subtitle 2", '<p:ph type="subTitle" idx="1"/>', box(size, 1524000, 3602038, 9144000, 1655762), lang)
      );
    case "obj":
      return (
        placeholderShape(2, "Title 1", '<p:ph type="title"/>', box(size, 838200, 365125, 10515600, 1325563), lang) +
        placeholderShape(3, "Content Placeholder 2", '<p:ph type="body" idx="1"/>', box(size, 838200, 1825625, 10515600, 4351338), lang)
      );
    case "titleOnly":
      return placeholderShape(2, "Title 1", '<p:ph type="title"/>', box(size, 838200, 365125, 10515600, 1325563), lang);
  }
}

/** マスターのタイトルと本文のプレースホルダー。レイアウトのプレースホルダーは種類で照合してこれを継承する。 */
export function masterPlaceholders(size: { cx: number; cy: number }, lang: string): string {
  return (
    placeholderShape(2, "Title Placeholder 1", '<p:ph type="title"/>', box(size, 838200, 365125, 10515600, 1325563), lang) +
    placeholderShape(3, "Text Placeholder 2", '<p:ph type="body" idx="1"/>', box(size, 838200, 1825625, 10515600, 4351338), lang)
  );
}

export function layoutXml(
  kind: LayoutKind,
  size: { cx: number; cy: number },
  spTreeRoot: string,
  footers: readonly FooterKind[],
  lang: string,
): string {
  return (
    `${XML_DECL}<p:sldLayout ${PML_NS}${attrs({ type: kind, preserve: "1" })}>` +
    `<p:cSld${attrs({ name: LAYOUT_NAME[kind] })}><p:spTree>${spTreeRoot}${layoutPlaceholders(kind, size, lang)}${footerPlaceholders(footers, size, lang)}</p:spTree></p:cSld>` +
    "<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>" +
    "</p:sldLayout>"
  );
}
