import { type Deck, type MasterLayout, masterPlaceholder, type Slide, type SlideElement, type SlideMaster } from "@ptica/core/engine";
import { REL, type Relationship } from "./package.ts";
import { FOOTER_PLACEHOLDERS } from "./placeholders.ts";
import { commonSlideXml, type SlideContext, textListStyleXml } from "./slide.ts";
import { attrs, PML_NS, XML_DECL } from "./xml.ts";

const TYPES = { title: "title", body: "body", picture: "pic", slideNumber: "sldNum", footer: "ftr", date: "dt" } as const;

/** idxはレイアウト内で一意にし、スライドへ引き継ぐ。親マスターとは種類で対応する。 */
export function designPlaceholders(surface: SlideMaster | MasterLayout | Slide, source?: SlideMaster | MasterLayout): Map<string, string> {
  const upstream = source && "masterId" in source ? designPlaceholders(source) : new Map<string, string>();
  return new Map(
    surface.elements.flatMap((el, i) => {
      const ph = el.placeholder;
      if (!ph) return [];
      return [
        [
          el.id,
          (ph.sourceId && upstream.get(ph.sourceId)) ||
            `<p:ph${attrs({ type: TYPES[ph.kind], idx: (source ? source.elements.length : 0) + i + 1 })}/>`,
        ],
      ];
    }),
  );
}

export function inheritDesign(ctx: SlideContext, elements: SlideElement[], source: SlideMaster | MasterLayout): void {
  ctx.inheritedBackground = source.background;
  for (const el of elements) {
    const original = source.elements.find((s) => s.id === el.placeholder?.sourceId);
    if (original) ctx.inherited.set(el.id, original);
  }
}

const COLOR_MAP =
  '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>';
export function designMasterXml(
  master: SlideMaster,
  ctx: SlideContext,
  layoutNumbers: number[],
  firstLayoutId: number,
  themeNumber = 1,
): string {
  ctx.design = true;
  ctx.rels.splice(
    0,
    ctx.rels.length,
    ...layoutNumbers.map(
      (n, i): Relationship => ({ id: `rId${i + 1}`, type: REL.slideLayout, target: `../slideLayouts/slideLayout${n}.xml` }),
    ),
    { id: `rId${layoutNumbers.length + 1}`, type: REL.theme, target: `../theme/theme${themeNumber}.xml` },
  );
  const body = commonSlideXml(master, ctx);
  const ids = layoutNumbers.length
    ? `<p:sldLayoutIdLst>${layoutNumbers.map((n, i) => `<p:sldLayoutId id="${firstLayoutId + n - 1}" r:id="rId${i + 1}"/>`).join("")}</p:sldLayoutIdLst>`
    : "";
  const style = (kind: "title" | "body") => {
    const source = master.elements.find((el) => el.placeholder?.kind === kind && el.type === "shape" && el.text);
    return source?.type === "shape" ? source.text! : masterPlaceholder("default", kind).text!;
  };
  const styles =
    `<p:txStyles><p:titleStyle>${textListStyleXml(style("title").paragraphs, ctx)}</p:titleStyle>` +
    `<p:bodyStyle>${textListStyleXml(style("body").paragraphs, ctx)}</p:bodyStyle>` +
    `<p:otherStyle>${textListStyleXml(style("body").paragraphs.slice(0, 1), ctx)}</p:otherStyle></p:txStyles>`;
  return `${XML_DECL}<p:sldMaster ${PML_NS}>${body}${COLOR_MAP}${ids}<p:hf sldNum="1"/>${styles}</p:sldMaster>`;
}
export function designLayoutXml(layout: MasterLayout, masterNumber: number, ctx: SlideContext): string {
  ctx.design = true;
  ctx.rels.splice(0, ctx.rels.length, { id: "rId1", type: REL.slideMaster, target: `../slideMasters/slideMaster${masterNumber}.xml` });
  return `${XML_DECL}<p:sldLayout ${PML_NS} type="cust" preserve="1"${attrs({ showMasterSp: layout.hideMasterGraphics ? false : undefined })}>${commonSlideXml(layout, ctx)}<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr><p:hf sldNum="1"/></p:sldLayout>`;
}

export function customSlidePlaceholders(deck: Deck, slide: Slide): Map<string, string> {
  const layout = deck.masterLayouts?.find((l) => l.id === slide.masterLayoutId);
  if (!layout) return new Map();
  const source = designPlaceholders(
    layout,
    deck.masters?.find((m) => m.id === layout.masterId),
  );
  return new Map(
    slide.elements.flatMap((el) => {
      const kind = el.placeholder?.kind;
      const ph =
        (el.placeholder?.sourceId && source.get(el.placeholder.sourceId)) ||
        (kind === "footer" || kind === "date" ? FOOTER_PLACEHOLDERS[kind] : undefined);
      return ph ? [[el.id, ph]] : [];
    }),
  );
}
