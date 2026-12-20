import { type Deck, type Section, sameJson } from "@ptica/core/engine";
import { codePoints, nodes, p } from "./import/helpers.ts";
import type { PptxPackage } from "./import/index.ts";
import type { XmlNode } from "./import/xml.ts";
import { scopedGuid } from "./page-numbering.ts";
import { attrs } from "./xml.ts";
export const SECTION_NS = "http://schemas.microsoft.com/office/powerpoint/2010/main";
export function sectionsXml(sections: Section[] | undefined, slideIds: string[]): string {
  if (!sections?.length) return "";
  const indexes = new Map(slideIds.map((id, i) => [id, 256 + i]));
  return `<p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"><p14:sectionLst xmlns:p14="${SECTION_NS}">${sections.map((s, i) => `<p14:section${attrs({ name: s.name, id: scopedGuid("section", 0, i + 1) })}><p14:sldIdLst>${s.slideIds.map((id) => `<p14:sldId id="${indexes.get(id)}"/>`).join("")}</p14:sldIdLst></p14:section>`).join("")}</p14:sectionLst></p:ext>`;
}
/** unnamed is the name of a section without one. */
export function readSections(pkg: PptxPackage, root: XmlNode, deck: Deck, unnamed: string): Section[] | undefined {
  const list = nodes(p(root, "extLst"))
    .flatMap((ext) => nodes(ext))
    .find((n) => n.namespace === SECTION_NS && n.name === "sectionLst");
  if (!list) return;
  const ids = new Map(pkg.slides.map((s, i) => [s.id, deck.slides[i]!.id]));
  const sections = nodes(list)
    .filter((n) => n.namespace === SECTION_NS && n.name === "section")
    .map((section, i) => ({
      id: `section-${i + 1}`,
      name: codePoints(section.attributes.name, 120) || unnamed,
      slideIds: nodes(nodes(section).find((n) => n.namespace === SECTION_NS && n.name === "sldIdLst"))
        .map((n) => ids.get(n.attributes.id ?? ""))
        .filter((id): id is string => !!id),
    }));
  if (
    !sameJson(
      sections.flatMap((s) => s.slideIds),
      deck.slides.map((s) => s.id),
    )
  ) {
    pkg.diagnostics.add(
      "invalid-sections",
      "Did not import sections because their slide membership does not follow the slide order.",
      { part: pkg.presentationPart },
      "omitted",
    );
    return;
  }
  return sections;
}
