import {
  applyOperation,
  createSlide,
  type Deck,
  type ExtensionRegistry,
  Id,
  type MasterLayout,
  type Operation,
  type Placeholder,
  type SlideElement,
  type SlideMaster,
  upsertMasterLayout,
  upsertSlideMaster,
} from "@ptica/core/app-api";
import { type Static, Type } from "typebox";
import { type AddContent, Content, expandLayout, type SvgPreparer, UpdateContent } from "./layout.ts";
import { editError } from "./tool-error.ts";
import { updateContent } from "./update-content.ts";

const object = <T extends Record<string, import("typebox").TSchema>>(properties: T, description: string) =>
  Type.Object(properties, { additionalProperties: false, description });
const designId = Type.String({
  minLength: 1,
  maxLength: 128,
  pattern: "^[A-Za-z0-9._:-]+$",
  description: "Master or layout ID from read_deck designs",
});
const PlaceholderKind = Type.Union(
  [
    Type.Literal("title"),
    Type.Literal("body"),
    Type.Literal("picture"),
    Type.Literal("slideNumber"),
    Type.Literal("footer"),
    Type.Literal("date"),
  ],
  {
    description:
      "Placeholder kind. Slides inherit placeholders from layouts. Layout placeholders automatically link to master placeholders of the same kind. Only text supports placeholders.",
  },
);

export const AddDesignContent = object(
  { type: Type.Literal("addDesignContent"), designId, content: Content, placeholder: Type.Optional(PlaceholderKind) },
  "Add text, shapes, images, SVG, or custom elements to a master or layout using addContent syntax in points. Supply x, y, width, and height. Use placeholder for a placeholder, whose text is the prompt that slides show while it is empty.",
);
export const UpdateDesignContent = object(
  { ...UpdateContent.properties, type: Type.Literal("updateDesignContent"), designId },
  "Edit a master or layout element using updateContent syntax in points. Omitted properties retain their values.",
);
export const RemoveDesignElement = object(
  { type: Type.Literal("removeDesignElement"), designId, elementId: Id },
  "Remove a master or layout element. Previously applied slides keep their content.",
);
export type DesignCommand = Static<typeof AddDesignContent> | Static<typeof UpdateDesignContent> | Static<typeof RemoveDesignElement>;

type Design = { kind: "master"; design: SlideMaster } | { kind: "layout"; design: MasterLayout };
function findDesign(deck: Deck, id: string): Design {
  const master = deck.masters?.find((m) => m.id === id);
  if (master) return { kind: "master", design: master };
  const layout = deck.masterLayouts?.find((l) => l.id === id);
  if (layout) return { kind: "layout", design: layout };
  throw editError("not-found", `Master or layout not found: ${id}`);
}
function upsert(deck: Deck, target: Design, elements: SlideElement[]): Operation[] {
  return target.kind === "master"
    ? upsertSlideMaster(deck, { ...target.design, elements })
    : upsertMasterLayout(deck, { ...target.design, elements });
}
/** 原本の要素を一時的なスライドに置き、スライド用の作成・編集と同じ処理で要素を作る。 */
function scratch(deck: Deck, target: Design): { deck: Deck; slideId: string } {
  const slideId = "__design__";
  const theme =
    target.kind === "master"
      ? (target.design.theme ?? deck.theme)
      : (deck.masters?.find((m) => m.id === target.design.masterId)?.theme ?? deck.theme);
  return { deck: { ...deck, theme, slides: [{ ...createSlide(slideId), elements: target.design.elements }] }, slideId };
}
function idInUse(deck: Deck, id: string): boolean {
  const visit = (elements: readonly SlideElement[]): boolean =>
    elements.some((el) => el.id === id || (el.type === "group" && visit(el.children)));
  return (
    deck.slides.some((s) => s.id === id || visit(s.elements)) ||
    (deck.masters ?? []).some((m) => m.id === id || visit(m.elements)) ||
    (deck.masterLayouts ?? []).some((l) => l.id === id || visit(l.elements)) ||
    deck.assets.some((a) => a.id === id)
  );
}

export function* designCommandSteps(
  deck: Deck,
  command: DesignCommand,
): Generator<{ deck: Deck; edit: Static<typeof AddContent> }, Operation[], Operation[]> {
  const target = findDesign(deck, command.designId);
  if (command.type === "removeDesignElement") {
    if (!target.design.elements.some((el) => el.id === command.elementId))
      throw editError("not-found", `Element not found in the master or layout: ${command.elementId}`);
    return upsert(
      deck,
      target,
      target.design.elements.filter((el) => el.id !== command.elementId),
    );
  }
  const temp = scratch(deck, target);
  if (command.type === "updateDesignContent") {
    if (!target.design.elements.some((el) => el.id === command.elementId))
      throw editError("not-found", `Element not found in the master or layout: ${command.elementId}`);
    const { designId: _, ...rest } = command;
    let working = temp.deck;
    for (const op of updateContent(working, { ...rest, type: "updateContent" })) working = applyOperation(working, op).deck;
    return upsert(deck, target, working.slides[0]!.elements);
  }
  const { content, placeholder } = command;
  if ([content.x, content.y, content.width, content.height].some((n) => n === undefined))
    throw editError("invalid-edit", "Supply x, y, width, and height in points for a master or layout element.");
  if (idInUse(deck, content.id)) throw editError("duplicate-id", `ID already in use: ${content.id}`);
  if (placeholder && content.type !== "text") throw editError("invalid-edit", "Only text can be a placeholder.");
  // 通常のスライドと同じホストに展開を委ね、SVGの登録や拡張要素の作成も同じ経路を通す。
  const operations = yield { deck: temp.deck, edit: { type: "addContent", slideId: temp.slideId, content } };
  const inserted = operations.flatMap((op) => (op.type === "insertElement" ? [op.element] : []));
  const elements = inserted.map((el): SlideElement => {
    if (!placeholder) return el;
    const source =
      target.kind === "layout"
        ? deck.masters
            ?.find((m) => m.id === target.design.masterId)
            ?.elements.find((e) => e.placeholder?.kind === placeholder && !e.placeholder.sourceId)
        : undefined;
    const value: Placeholder = { kind: placeholder, ...(source ? { sourceId: source.id } : {}) };
    return {
      ...el,
      placeholder: value,
      role: placeholder === "title" ? "title" : placeholder === "body" ? "body" : "none",
      ...(placeholder === "slideNumber" && el.type === "shape" ? { pageNumber: { visible: true } } : {}),
    } as SlideElement;
  });
  return [...operations.filter((op) => op.type === "insertAsset"), ...upsert(deck, target, [...target.design.elements, ...elements])];
}

export function expandDesignCommand(
  deck: Deck,
  command: DesignCommand,
  extensions?: ExtensionRegistry,
  prepareSvg?: SvgPreparer,
): Operation[] {
  const steps = designCommandSteps(deck, command);
  let step = steps.next();
  while (!step.done) {
    const { deck: working, edit } = step.value;
    step = steps.next(expandLayout(working, edit, undefined, extensions, undefined, prepareSvg));
  }
  return step.value;
}
