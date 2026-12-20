import type { TSchema } from "typebox";
import Value from "typebox/value";
import { coreValidation, type ModelValidation } from "./check-schemas.ts";
import type { Deck, SlideElement } from "./drawing-view.ts";
import { customElements, elementIds, forEachHeldId, ownedIds, surfaceIds, walkElements } from "./element-traits.ts";
import { checkSlideSchema } from "./initialize.ts";
import { jsonSchemaOf } from "./json-schema.ts";
import { metadataErrors } from "./metadata-validation.ts";
import { OPERATIONS } from "./operations.ts";

import { semanticChecks } from "./semantics.ts";

export interface Diagnostic {
  severity: "error" | "warning";
  code: string;
  message: string;
  /** 問題の場所。例: ["slides", 0, "elements", 2, "frame"] */
  path: (string | number)[];
}

/**
 * ドキュメントを検証する。
 * スキーマに合わない場合はスキーマのエラーだけを返し、意味の検証は行わない。
 */
export function validateDeck(input: unknown, model: ModelValidation = coreValidation): Diagnostic[] {
  const schemaErrors = validateSchema(input, model);
  if (schemaErrors.length) return schemaErrors;
  return [...semanticChecks(input as Deck, undefined, model)].flat();
}

/**
 * The IDs of the slides whose objects differ between two versions: the slides edited, inserted or deleted. An edit
 * copies only the slides it changes, so these are the slides that the validation after an edit checks, and the slides
 * that Changes.slides must name.
 */
export function changedSlideIds(before: Deck, after: Deck): string[] {
  // Copy the frozen lists first: V8 reads a frozen array by index several times slower than it copies one.
  const [old, slides] = [[...before.slides], [...after.slides]];
  // Most edits keep every slide in its place, as each move of a drag does, so compare by position first.
  if (old.length === slides.length) {
    const changed: string[] = [];
    let i = 0;
    for (; i < slides.length && (slides[i] === old[i] || slides[i]!.id === old[i]!.id); i++)
      if (slides[i] !== old[i]) changed.push(slides[i]!.id);
    if (i === slides.length) return changed;
  }
  const previous = new Map(old.map((slide) => [slide.id, slide]));
  const changed = slides.filter((slide) => previous.get(slide.id) !== slide).map((slide) => slide.id);
  for (const slide of slides) previous.delete(slide.id);
  return [...changed, ...previous.keys()];
}

/**
 * Validation after an edit. It assumes that the previous version passed validation and that shared settings, such as
 * the theme and assets, did not change. The schema is checked only on the changed slides, with the same result as a
 * check of the whole document. The semantic checks, such as duplicate IDs, also cover only the changed slides when the
 * edit cannot affect the rest of the document (unchangedOutside or structuralOnly), and the whole document otherwise. A
 * check of only the changed slides does not report the warnings of the other slides again. When a value of the whole
 * document changed, use validateDeck.
 */
export function validateSlideChanges(
  deck: Deck,
  slideIds: readonly string[],
  previous?: Deck,
  model: ModelValidation = coreValidation,
): Diagnostic[] {
  const changed = new Set(slideIds);
  for (const [i, slide] of deck.slides.entries()) {
    if (!changed.has(slide.id) || checkSlideSchema(slide, model)) continue;
    return schemaErrors(model.slide, slide, "schema", ["slides", i]);
  }
  const partial = previous && (unchangedOutside(previous, deck, changed) || structuralOnly(previous, deck, changed));
  return [...semanticChecks(deck, partial ? changed : undefined, model)].flat();
}

/**
 * The result of validateDeck, split into schema errors, document-wide checks and the checks of each slide. Keeping the
 * parts lets an edit of some slides recompute only those slides with updateDeckDiagnostics.
 */
export interface DeckDiagnostics {
  readonly schema: readonly Diagnostic[];
  readonly document: readonly Diagnostic[];
  readonly slides: readonly (readonly Diagnostic[])[];
}

export function deckDiagnostics(input: unknown, model: ModelValidation = coreValidation): DeckDiagnostics {
  const schema = validateSchema(input, model);
  if (schema.length) return { schema, document: [], slides: [] };
  const [document = [], ...slides] = semanticChecks(input as Deck, undefined, model);
  return { schema: [], document, slides };
}

/** The diagnostics in the order validateDeck reports them. */
export function flattenDiagnostics(diagnostics: DeckDiagnostics): Diagnostic[] {
  return diagnostics.schema.length ? [...diagnostics.schema] : [...diagnostics.document, ...diagnostics.slides.flat()];
}

/**
 * deckDiagnostics of `deck` after an edit that changed only the given slides, computed from the diagnostics of the
 * previous version: the changed slides are checked again and the other parts are reused. `before` and `after` are the
 * documents whose slide identity shows what changed. For a drawing view they are the stored documents it was resolved
 * from, and an unchanged stored slide must resolve to the same view slide.
 *
 * The checks of an unchanged slide depend only on that slide and on what unchangedOutside keeps the same, so the result
 * equals deckDiagnostics(deck). Returns undefined when the whole document must be checked: the previous version had
 * errors, or the edit reached beyond the changed slides.
 */
export function updateDeckDiagnostics(
  previous: DeckDiagnostics,
  deck: Deck,
  before: Deck,
  after: Deck,
  slideIds: readonly string[],
  model: ModelValidation = coreValidation,
): DeckDiagnostics | undefined {
  if (previous.schema.length || [...previous.document, ...previous.slides.flat()].some((d) => d.severity === "error")) return undefined;
  const changed = new Set(slideIds);
  if (previous.slides.length !== after.slides.length || deck.slides.length !== after.slides.length) return undefined;
  if (!unchangedOutside(before, after, changed)) return undefined;
  const indexes = after.slides.flatMap((slide, i) => (changed.has(slide.id) ? [i] : []));
  // A schema error is rare and rejects the edit, so report it exactly as validateDeck does.
  if (indexes.some((i) => !checkSlideSchema(deck.slides[i]!, model))) return deckDiagnostics(deck, model);
  const groups = semanticChecks(deck, changed, model);
  // When only some slides are checked, the document-wide group is empty; the previous one still applies.
  groups.next();
  const slides = [...previous.slides];
  for (const i of indexes) slides[i] = groups.next().value ?? [];
  return { schema: [], document: previous.document, slides };
}

/**
 * スライドの追加・削除で、変わったスライド以外の検査の結果が変わらないか。満たせば変わったスライドだけを調べればよい。
 * - アセット・原本・既定のレイアウトがそのまま、残ったスライドは前の版と同じオブジェクトで、並びも同じ
 * - 変わったスライドは独自要素を持たず、スライド・要素の削除があるときは文書に独自要素がない（他の要素を参照する）
 * - 変わったスライド（と変わったセクション）のIDが、互いにも、他のスライド・原本・アセット・セクションとも重ならない
 * - セクションが全スライドを文書順に分けている
 * 重なりやセクションの誤りがあれば false にして文書全体を検査し、全体の検査と同じ診断を返す。
 */
function structuralOnly(previous: Deck, deck: Deck, changed: ReadonlySet<string>): boolean {
  if (
    previous.assets !== deck.assets ||
    previous.masters !== deck.masters ||
    previous.masterLayouts !== deck.masterLayouts ||
    previous.defaultMasterLayoutId !== deck.defaultMasterLayoutId
  )
    return false;
  const before = new Map(previous.slides.map((slide) => [slide.id, slide]));
  const fresh: string[] = [];
  const kept: Deck["slides"] = [];
  for (const slide of deck.slides) {
    if (changed.has(slide.id)) {
      if (!collectIds(slide.elements, fresh)) return false;
      fresh.push(slide.id);
    } else if (before.get(slide.id) === slide) kept.push(slide);
    else return false;
  }
  // 追加・削除だけを対象にする。前の版からあるスライドの並びが変わったときは文書全体を調べる。
  const present = new Set(deck.slides.map((slide) => slide.id));
  const remaining = deck.slides.filter((slide) => before.has(slide.id)).map((slide) => slide.id);
  if (previous.slides.filter((slide) => present.has(slide.id)).some((slide, i) => slide.id !== remaining[i])) return false;
  if (customElements(deck).length) {
    // スライドが残っていても、要素の削除や同じIDのスライドへの置換で別の面からの参照が切れる。
    // 参照先は要素だけなので、表の行・列・セルのIDは数えない。変更したスライド間の移動ではIDが残る。
    const remainingElements = new Set(
      deck.slides.filter((slide) => changed.has(slide.id)).flatMap((slide) => slide.elements.flatMap(elementIds)),
    );
    if (
      previous.slides.some(
        (slide) =>
          !present.has(slide.id) ||
          (changed.has(slide.id) && slide.elements.some((element) => elementIds(element).some((id) => !remainingElements.has(id)))),
      )
    )
      return false;
  }
  if (previous.sections !== deck.sections) fresh.push(...(deck.sections ?? []).map((section) => section.id));
  if (deck.sections?.length) {
    const order = deck.sections.flatMap((section) => section.slideIds);
    if (order.length !== deck.slides.length || order.some((id, i) => id !== deck.slides[i]!.id)) return false;
  }
  const seen = new Set<string>();
  const others = [
    ...kept.map(surfaceIds),
    ...[...(deck.masters ?? []), ...(deck.masterLayouts ?? [])].map(surfaceIds),
    new Set(deck.assets.map((asset) => asset.id)),
    ...(previous.sections === deck.sections ? [new Set((deck.sections ?? []).map((section) => section.id))] : []),
  ];
  for (const id of fresh) {
    if (seen.has(id) || others.some((ids) => ids.has(id))) return false;
    seen.add(id);
  }
  return true;
}

/**
 * Collects the IDs that a slide holds in document order, to find IDs that must be unique across the document being
 * added, removed or swapped. Returns false when the slide has a custom element.
 */
function collectIds(elements: readonly SlideElement[], ids: string[]): boolean {
  // Adding or replacing a slide with a custom element still checks the whole document. semanticChecks checks the
  // references of a custom element against the whole document either way, but this rule has not been narrowed as
  // unchangedOutside was, since such edits do not repeat on every step of a drag.
  let custom = false;
  walkElements(elements, (el) => {
    if (el.type === "custom") custom = true;
    forEachHeldId(el, (id) => ids.push(id));
  });
  return !custom;
}

/**
 * previous は検証済みなので、次を満たせば、文書全体にまたがる検査（IDの重複、参照先、原本、セクション）の
 * 結果は変わらず、変わったスライドの中だけを調べれば足りる。
 * - スライドの並びと、変わったスライド以外がそのまま
 * - アセット・原本・セクションがそのまま
 * - 変わったスライドのIDの並びがそのまま
 * 1つでも満たさなければ、文書全体を検査する。
 */
function unchangedOutside(previous: Deck, deck: Deck, changed: ReadonlySet<string>): boolean {
  if (
    previous.assets !== deck.assets ||
    previous.masters !== deck.masters ||
    previous.masterLayouts !== deck.masterLayouts ||
    previous.sections !== deck.sections ||
    previous.defaultMasterLayoutId !== deck.defaultMasterLayoutId ||
    previous.slides.length !== deck.slides.length
  )
    return false;
  for (const [i, slide] of deck.slides.entries()) {
    const before = previous.slides[i]!;
    if (slide === before) continue;
    if (slide.id !== before.id || !changed.has(slide.id)) return false;
    if (slide.elements.length !== before.elements.length) return false;
    for (const [index, el] of slide.elements.entries()) {
      const old = before.elements[index]!;
      // A custom element can reference other elements. The IDs of the document stay the same, so semanticChecks checks
      // its references against the whole document.
      if (old.type !== el.type || old.id !== el.id) return false;
      // 単一IDの要素や、同じ不変要素の子のIDは列挙し直さなくてよい。
      if (old === el || (el.type !== "group" && el.type !== "table")) continue;
      const ids = ownedIds(el),
        prior = ownedIds(old);
      if (ids.length !== prior.length || ids.some((id, n) => id !== prior[n])) return false;
    }
  }
  return true;
}

// 実行時のevalを使わない事前生成済みの検証器。詳しいエラーは失敗したときだけ求める。
function validateSchema(input: unknown, model: ModelValidation): Diagnostic[] {
  const metadata = metadataErrors(input);
  if (metadata.length) return metadata;
  if (model.checks.deck!(input)) return [];
  return schemaErrors(model.deck, input, "schema", []);
}

/** スキーマの検証エラーを Diagnostic にする。重複と、分かりにくいエラーをまとめる。 */
/** スキーマに合わない箇所を、直すべき場所ごとの診断にする（共用体の分岐ごとのエラーなどは省く）。 */
const errorSchemas = new WeakMap<TSchema, TSchema>();

export function schemaErrors(schema: TSchema, input: unknown, code: string, prefix: (string | number)[]): Diagnostic[] {
  const out: Diagnostic[] = [];
  const seen = new Set<string>();
  let compact = errorSchemas.get(schema);
  if (!compact) {
    // 重複した図形・文字スキーマを参照へまとめ、診断時のスキーマ走査量を抑える。
    compact = jsonSchemaOf(schema) as TSchema;
    errorSchemas.set(schema, compact);
  }
  for (const e of Value.Errors(compact, input)) {
    // 共用体のどの分岐にも合わなかったことを示すだけのエラーは省く。個々の理由が別に出る。
    if (e.keyword === "anyOf") continue;
    // 定義にないプロパティは、プロパティ自体の位置で名前を示す（親の位置のエラーは省く）。
    if (e.keyword === "additionalProperties") continue;
    const path = parsePointer(e.instancePath);
    const message = e.keyword === "boolean" ? `Unknown property: ${String(path.at(-1))}` : e.message;
    const key = `${e.instancePath} ${message}`;
    if (seen.has(key)) continue;
    seen.add(key);
    const diagnosticCode =
      code === "schema" &&
      (schema === coreValidation.deck || schema === coreValidation.slide) &&
      ["geometry", "customGeometry"].includes(String(path.at(-1)))
        ? "basic-geometry"
        : code;
    out.push({ severity: "error", code: diagnosticCode, message, path: [...prefix, ...path] });
  }
  if (!out.length) out.push({ severity: "error", code, message: "Invalid structure.", path: prefix });
  return out;
}

function parsePointer(pointer: string): (string | number)[] {
  if (pointer === "") return [];
  return pointer
    .slice(1)
    .split("/")
    .map((s) => s.replace(/~1/g, "/").replace(/~0/g, "~"))
    .map((s) => (/^\d+$/.test(s) ? Number(s) : s));
}

/**
 * 操作の形を、適用する前に検証する。定義にないプロパティや操作の種類も拒否する。
 * 結果のドキュメントが正しくても、許可しない属性の変更は履歴（逆操作）の整合性を壊しうるため。
 */
export function validateOperations(input: unknown, model: ModelValidation = coreValidation): Diagnostic[] {
  if (!Array.isArray(input))
    return [{ severity: "error", code: "invalid-operation", message: "Pass operations as an array.", path: ["operations"] }];
  const out: Diagnostic[] = metadataErrors(input, ["operations"]);
  if (out.length) return out;
  for (const [i, op] of input.entries()) {
    const type = typeof op === "object" && op !== null ? (op as { type?: unknown }).type : undefined;
    const schema = typeof type === "string" && Object.hasOwn(OPERATIONS, type) ? OPERATIONS[type as keyof typeof OPERATIONS] : undefined;
    if (!schema) {
      const known = Object.keys(OPERATIONS).join(", ");
      out.push({
        severity: "error",
        code: "invalid-operation",
        message: `Invalid operation type ${String(type)}. Supported types: ${known}`,
        path: ["operations", i, "type"],
      });
      continue;
    }
    const key = `op:${type}`;
    if (!model.checks[key]!(op)) out.push(...schemaErrors(model.schemas[key]!, op, "invalid-operation", ["operations", i]));
  }
  return out;
}
