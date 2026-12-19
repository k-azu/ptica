import type { Deck, Diagnostic, SlideElement } from "@ptica/core/app-api";

type Path = (string | number)[];
const SURFACES = ["masters", "masterLayouts", "slides"] as const;

/** The position of each element of the document by ID, such as ["slides", 0, "elements", 2, "children", 1]. */
export function elementPaths(deck: Deck): Map<string, Path> {
  const paths = new Map<string, Path>();
  const visit = (list: readonly SlideElement[], path: Path) => {
    for (const [i, el] of list.entries()) {
      paths.set(el.id, [...path, i]);
      if (el.type === "group") visit(el.children, [...path, i, "children"]);
    }
  };
  for (const key of SURFACES)
    deck[key]?.forEach((surface, i) => {
      visit(surface.elements, [key, i, "elements"]);
    });
  return paths;
}

/** The element at the start of a position in the document, and the rest of the position, which is inside it. */
function elementAt(deck: Deck, path: readonly (string | number)[]): { id: string; rest: Path } | undefined {
  const [surface, index, key] = path;
  if (!SURFACES.includes(surface as never) || typeof index !== "number" || key !== "elements") return undefined;
  let list: readonly SlideElement[] | undefined = deck[surface as (typeof SURFACES)[number]]?.[index]?.elements;
  let found: SlideElement | undefined;
  let at = 3;
  while (list && typeof path[at] === "number") {
    const el: SlideElement | undefined = list[path[at] as number];
    if (!el) break;
    found = el;
    at++;
    if (el.type !== "group" || path[at] !== "children" || typeof path[at + 1] !== "number") break;
    list = el.children;
    at++;
  }
  return found && { id: found.id, rest: path.slice(at) };
}

/**
 * Locates diagnostics at positions in one document. A path that names an element by ID, as ["elements", id, ...rest],
 * or by its position in a copy of the document whose elements moved, becomes the position of that element in the
 * document. An element that replaced one of the document, such as one that converts a custom element, is located at the
 * element it replaced.
 */
export class ElementLocator {
  readonly #deck: Deck;
  readonly #paths: Map<string, Path>;
  readonly #origins = new Map<string, string>();

  constructor(deck: Deck) {
    this.#deck = deck;
    this.#paths = elementPaths(deck);
  }

  /** Records that elements, with their children, replace the element id. */
  replaced(id: string, elements: readonly SlideElement[]): void {
    for (const el of elements) {
      if (!this.#paths.has(el.id)) this.#origins.set(el.id, id);
      if (el.type === "group") this.replaced(id, el.children);
    }
  }

  /** copy is the document that the diagnostic's position refers to, when it is not the located document. */
  locate(diagnostic: Diagnostic, copy: Deck = this.#deck): Diagnostic {
    const { path } = diagnostic;
    const target = path[0] === "elements" && typeof path[1] === "string" ? { id: path[1], rest: path.slice(2) } : elementAt(copy, path);
    if (!target) return diagnostic;
    const own = this.#paths.get(target.id);
    if (own) return { ...diagnostic, path: [...own, ...target.rest] };
    const origin = this.#paths.get(this.#origins.get(target.id) ?? "");
    return origin ? { ...diagnostic, path: origin } : diagnostic;
  }
}
