import { OperationError } from "./apply.ts";
import { surfaceAssetIds } from "./asset-references.ts";
import { coreValidation, type ModelValidation } from "./check-schemas.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck, TemplateSet } from "./drawing-view.ts";
import { metadataErrors } from "./metadata-validation.ts";
import { resolvePageNumbers } from "./page-numbering.ts";
import { TEMPLATE_SET_VERSION } from "./schema.ts";

import { subsetSections } from "./sections.ts";
import { copyJson } from "./snapshot.ts";
import { insertTemplateSlide } from "./templates.ts";
import { type Diagnostic, schemaErrors, validateDeck } from "./validate.ts";

export function validateTemplateSet(input: unknown, model: ModelValidation = coreValidation): Diagnostic[] {
  const invalid = metadataErrors(input);
  if (invalid.length) return invalid;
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

/** Clone only the selected slides and the assets used by those slides, masters, and layouts. */
export function createTemplateSet(
  deck: Deck,
  name: string,
  layouts: TemplateSet["layouts"],
  model: ModelValidation = coreValidation,
): TemplateSet {
  const slides = layouts.map((layout) => {
    const slide = deck.slides.find((s) => s.id === layout.slideId);
    if (!slide) throw new OperationError("not-found", "Source slide for the layout not found.");
    return slide;
  });
  const used = new Set<string>();
  for (const surface of [...slides, ...(deck.masters ?? []), ...(deck.masterLayouts ?? [])]) {
    for (const id of surfaceAssetIds(surface)) used.add(id);
  }
  const set: TemplateSet = copyJson({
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
  });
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
