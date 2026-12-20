import { OperationError } from "./apply.ts";
import { coreValidation, isJsonValue, type ModelValidation } from "./check-schemas.ts";
import type { Deck, Slide, SlideElement } from "./drawing-view.ts";
import { metadataErrors } from "./metadata-validation.ts";
import { resolvePageNumbers } from "./page-numbering.ts";

import { semanticChecks } from "./semantics.ts";
import { copyJson, freezeSnapshot, isSnapshot } from "./snapshot.ts";
import { normalizeDeck } from "./text.ts";
import { type Diagnostic, schemaErrors } from "./validate.ts";

const checkedByModel = new WeakMap<ModelValidation, WeakSet<object>>();
/**
 * Data of custom elements that is a JsonValue and frozen all the way down, so it cannot change. The data of a chart can
 * be large, and moving or resizing the element replaces the element but keeps its data, on every step of a drag. A model
 * has the customHeader check only when it checks the data as a JsonValue.
 */
const checkedData = new WeakSet<object>();

/**
 * Whether every object in the value is frozen. A host can freeze only the outside of a value, so the check of a frozen
 * element does not show it. Checked once for each value that is remembered.
 */
function frozenThroughout(value: object): boolean {
  const pending: unknown[] = [value];
  while (pending.length) {
    const next = pending.pop();
    if (typeof next !== "object" || next === null) continue;
    if (!Object.isFrozen(next)) return false;
    pending.push(...Object.values(next));
  }
  return true;
}

function checkCustom(element: object, checks: ModelValidation["checks"]): boolean {
  if (!checks.customHeader) return checks.custom!(element);
  if (!checks.customHeader(element)) return false;
  const { data } = element as { data?: unknown };
  const stored = typeof data === "object" && data !== null;
  if (stored && checkedData.has(data)) return true;
  if (!isJsonValue(data)) return false;
  if (stored && frozenThroughout(data)) checkedData.add(data);
  return true;
}

export function checkSlideSchema(slide: unknown, model: ModelValidation = coreValidation): boolean {
  let checkedElements = checkedByModel.get(model);
  if (!checkedElements) {
    checkedElements = new WeakSet();
    checkedByModel.set(model, checkedElements);
  }
  const schemaChecks = model.checks;
  if (!schemaChecks.slideHeader!(slide)) return false;
  const pending: unknown[] = [...(slide as Slide).elements];
  const visited = new WeakSet<object>();
  while (pending.length) {
    const element = pending.pop();
    if (typeof element !== "object" || element === null || !("type" in element)) return false;
    if (visited.has(element)) throw new OperationError("invalid-document", "Invalid document: cyclic or duplicate element references.");
    visited.add(element);
    if (checkedElements.has(element)) continue;
    if (element.type === "shape") {
      if (!schemaChecks.shape!(element)) return false;
    } else if (element.type === "image") {
      if (!schemaChecks.image!(element)) return false;
    } else if (element.type === "table") {
      if (!schemaChecks.table!(element)) return false;
    } else if (element.type === "custom") {
      if (!checkCustom(element, schemaChecks)) return false;
    } else if (element.type === "group") {
      if (!schemaChecks.groupHeader!(element)) return false;
      for (const child of (element as Extract<SlideElement, { type: "group" }>).children) pending.push(child);
    } else return false;
    if (element.type !== "group" && isSnapshot(element)) checkedElements.add(element);
  }
  return true;
}

export function requireValid(diagnostics: Diagnostic[]): void {
  const errors = diagnostics.filter((d) => d.severity === "error");
  if (errors.length) throw new OperationError("invalid-document", `Invalid document: ${errors.map((e) => e.code).join(", ")}`);
}

/** 待機中は入力を変更しない。完成前のコピーは外へ公開しない。 */
export async function prepareEditorDeck(
  input: Deck,
  yieldControl: () => Promise<void>,
  model: ModelValidation = coreValidation,
): Promise<Deck> {
  const schemaChecks = model.checks;
  await yieldControl();
  requireValid(metadataErrors({ ...input, slides: [] }));
  if (!schemaChecks.deckHeader!(input)) requireValid(schemaErrors(model.schemas.deckHeader!, input, "schema", []));
  const slides = input.slides.slice();
  const deck = copyJson({ ...input, slides: [] }) as Deck;
  for (const [i, slide] of slides.entries()) {
    if (i % 4 === 0) await yieldControl();
    requireValid(metadataErrors(slide, ["slides", i]));
    if (!checkSlideSchema(slide, model)) requireValid(schemaErrors(model.slide, slide, "schema", ["slides", i]));
    const copy = copyJson(slide);
    deck.slides.push(freezeSnapshot(normalizeDeck({ ...deck, slides: [copy] }).slides[0]!));
  }
  await yieldControl();
  let chunk = 0;
  for (const diagnostics of semanticChecks(deck, undefined, model)) {
    requireValid(diagnostics);
    if (++chunk % 4 === 0) await yieldControl();
  }
  // 最後の待機でもキャンセルを受け付ける。入力の配列やオブジェクトは凍結しない。
  await yieldControl();
  return freezeSnapshot(resolvePageNumbers(deck));
}
