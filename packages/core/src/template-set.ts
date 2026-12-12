import { OperationError } from "./apply.ts";
import { elementAssetIds } from "./asset-references.ts";
import { coreValidation, type ModelValidation } from "./check-schemas.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck, TemplateSet } from "./drawing-view.ts";
import { resolvePageNumbers } from "./page-numbering.ts";
import { TEMPLATE_SET_VERSION } from "./schema.ts";

import { subsetSections } from "./sections.ts";
import { insertTemplateSlide } from "./templates.ts";
import { type Diagnostic, schemaErrors, validateDeck } from "./validate.ts";

export function validateTemplateSet(input: unknown, model: ModelValidation = coreValidation): Diagnostic[] {
  if (!model.checks.templateSet!(input)) return schemaErrors(model.schemas.templateSet!, input, "template-set", []);
  const set = input as TemplateSet;
  const result = validateDeck(set.deck, model).map((d) => ({ ...d, path: ["deck", ...d.path] }));
  const ids = new Set<string>(),
    names = new Set<string>();
  const fail = (message: string, path: (string | number)[]) => result.push({ severity: "error", code: "template-set", message, path });
  if (!set.name.trim()) fail("Enter a template set name.", ["name"]);
  for (const [i, layout] of set.layouts.entries()) {
    if (!layout.name.trim() || names.has(layout.name.trim())) fail("Layout names must not be empty or duplicated.", ["layouts", i, "name"]);
    if (ids.has(layout.slideId) || !set.deck.slides.some((s) => s.id === layout.slideId))
      fail("A layout slide is missing or duplicated.", ["layouts", i, "slideId"]);
    names.add(layout.name.trim());
    ids.add(layout.slideId);
  }
  if (set.deck.slides.some((s) => !ids.has(s.id))) fail("Every slide in the set needs a layout name.", ["layouts"]);
  return result;
}

export function assertTemplateSet(input: unknown, model: ModelValidation = coreValidation): asserts input is TemplateSet {
  const errors = validateTemplateSet(input, model).filter((d) => d.severity === "error");
  if (errors.length) throw new OperationError("invalid-template-set", errors.map((d) => d.message).join(" / "));
}

/** 選んだスライドと使用画像だけを複製する。原本の編集は既存の文書へ伝播しない。 */
export function createTemplateSet(
  deck: Deck,
  name: string,
  layouts: TemplateSet["layouts"],
  model: ModelValidation = coreValidation,
): TemplateSet {
  const used = new Set<string>();
  const slides = layouts.map((layout) => {
    const slide = deck.slides.find((s) => s.id === layout.slideId);
    if (!slide) throw new OperationError("not-found", "Source slide for the layout not found.");
    const visit = (elements: typeof slide.elements): void => {
      for (const el of elements) {
        for (const id of elementAssetIds(el)) used.add(id);
      }
    };
    visit(slide.elements);
    for (const surface of [...(deck.masters ?? []), ...(deck.masterLayouts ?? [])]) visit(surface.elements);
    return slide;
  });
  const set: TemplateSet = JSON.parse(
    JSON.stringify({
      format: "ptica-template-set",
      version: TEMPLATE_SET_VERSION,
      name: name.trim(),
      deck: {
        ...deck,
        ...(deck.sections
          ? {
              sections: subsetSections(
                deck,
                slides.map((s) => s.id),
              ),
            }
          : {}),
        slides,
        assets: deck.assets.filter((a) => used.has(a.id)),
      },
      layouts: layouts.map((l) => ({ ...l, name: l.name.trim() })),
    }),
  );
  set.deck = resolvePageNumbers(set.deck);
  assertTemplateSet(set, model);
  return set;
}

/** 色・フォントのテーマ参照を保持し、追加先のテーマでレイアウトを展開する。 */
export function insertTemplateLayout(
  deck: Deck,
  set: TemplateSet,
  slideId: string,
  id: string,
  index = deck.slides.length,
  model: ModelValidation = coreValidation,
): { operations: Operation[]; assetIds: Record<string, string> } {
  assertTemplateSet(set, model);
  if (!set.layouts.some((l) => l.slideId === slideId)) throw new OperationError("not-found", "Layout not found.");
  return insertTemplateSlide(deck, { ...set.deck, theme: deck.theme }, slideId, id, index);
}
