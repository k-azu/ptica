import type { Diagnostic } from "@ptica/core";
import { BASIC_GEOMETRIES, type Deck, type Fill, type PresetGeometry, type SlideElement } from "@ptica/core/app-api";
import { basicGradient } from "@ptica/drawingml/paint";

const geometries: ReadonlySet<PresetGeometry> = new Set(BASIC_GEOMETRIES);
type Path = Diagnostic["path"];

/** 基本編集で表せない描画を、枠・本文・配色を残して読み込む。編集時は同じ判定をエラーとして使う。 */
export function basicDrawing(deck: Deck): { deck: Deck; diagnostics: Diagnostic[] } {
  const diagnostics: Diagnostic[] = [];
  function report(code: string, path: Path, message: string) {
    diagnostics.push({ severity: "error", code, path, message });
  }
  function fill(value: Fill, path: Path): Fill {
    if (value.kind !== "gradient") return value;
    const paint = basicGradient(value);
    if (paint !== value)
      report("basic-gradient", path, "Basic gradients are linear or circular and have no tiling, flip or independent rotation.");
    return paint;
  }
  function element(el: SlideElement, path: Path): SlideElement {
    let next = el;
    if (el.type === "group") {
      const children = list(el.children, path.concat("children"));
      if (children !== el.children) next = { ...el, children };
    }
    if (el.type === "shape") {
      const paint = fill(el.fill, path.concat("fill"));
      if (el.customGeometry || !geometries.has(el.geometry)) {
        report(
          "basic-geometry",
          path.concat(el.customGeometry ? "customGeometry" : "geometry"),
          "Basic editing does not support this geometry. The frame and text are kept as a rectangle.",
        );
        const { customGeometry: _, ...shape } = el;
        next = { ...shape, geometry: "rect", adjustments: {}, fill: paint };
      } else if (paint !== el.fill) next = { ...el, fill: paint };
    }
    if (el.type === "image" && el.geometry && !geometries.has(el.geometry)) {
      report(
        "basic-geometry",
        path.concat("geometry"),
        "Basic editing does not support this clip geometry. The image and crop are kept in a rectangular frame.",
      );
      const { geometry: _, adjustments: __, ...image } = el;
      next = image;
    }
    if (el.type === "table") {
      const cells = el.cells.map((cell, i) => {
        const paint = fill(cell.fill, path.concat("cells", i, "fill"));
        return paint === cell.fill ? cell : { ...cell, fill: paint };
      });
      if (cells.some((cell, i) => cell !== el.cells[i])) next = { ...el, cells };
    }
    return next;
  }
  function list(elements: SlideElement[], path: Path) {
    const next = elements.map((el, i) => element(el, path.concat(i)));
    return next.some((el, i) => el !== elements[i]) ? next : elements;
  }
  function pages<T extends Pick<Deck["slides"][number], "elements" | "background">>(pages: T[], key: string): T[] {
    const next = pages.map((page, i) => {
      const background = fill(page.background, [key, i, "background"]),
        elements = list(page.elements, [key, i, "elements"]);
      if (background !== page.background || elements !== page.elements) return { ...page, background, elements };
      return page;
    });
    return next.some((p, i) => p !== pages[i]) ? next : pages;
  }
  const slides = pages(deck.slides, "slides"),
    masters = deck.masters && pages(deck.masters, "masters"),
    masterLayouts = deck.masterLayouts && pages(deck.masterLayouts, "masterLayouts");
  return {
    deck: diagnostics.length ? { ...deck, slides, ...(masters && { masters }), ...(masterLayouts && { masterLayouts }) } : deck,
    diagnostics,
  };
}
