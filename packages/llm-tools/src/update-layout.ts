import {
  applyOperation,
  type Deck,
  type FlowLayout,
  Id,
  type Operation,
  points,
  type TextMeasurer,
  validateDeck,
} from "@ptica/core/app-api";
import { reflowSlide } from "@ptica/core/engine";
import { type Static, Type } from "typebox";
import { editError } from "./tool-error.ts";

const object = <T extends Record<string, import("typebox").TSchema>>(properties: T) =>
  Type.Object(properties, { additionalProperties: false });
const pt = Type.Number({ minimum: 0, maximum: 100000, description: "pt" });
const dimensions = {
  width: Type.Optional(Type.Number({ minimum: 0.01, maximum: 100000 })),
  height: Type.Optional(Type.Number({ minimum: 0.01, maximum: 100000 })),
  x: Type.Optional(Type.Number({ minimum: -100000, maximum: 100000 })),
  y: Type.Optional(Type.Number({ minimum: -100000, maximum: 100000 })),
};
const container = {
  ...dimensions,
  gap: Type.Optional(pt),
  padding: Type.Optional(pt),
  widths: Type.Optional(Type.Array(Type.Number({ exclusiveMinimum: 0, maximum: 10000 }), { minItems: 1, maxItems: 100 })),
  columns: Type.Optional(Type.Integer({ minimum: 1, maximum: 100 })),
};
const ReferenceNode = Type.Cyclic(
  {
    ReferenceNode: Type.Union([
      object({
        type: Type.Literal("element"),
        elementId: Id,
        ...dimensions,
        mode: Type.Optional(Type.Union([Type.Literal("contain"), Type.Literal("cover")])),
      }),
      object({
        type: Type.Union([Type.Literal("rows"), Type.Literal("columns"), Type.Literal("grid"), Type.Literal("absolute")]),
        ...container,
        children: Type.Array(Type.Ref("ReferenceNode"), { minItems: 1, maxItems: 100 }),
      }),
    ]),
  },
  "ReferenceNode",
);
export const UpdateLayout = Type.Object(
  {
    type: Type.Literal("updateLayout"),
    slideId: Id,
    path: Type.Optional(
      Type.Array(Type.Integer({ minimum: 0 }), {
        maxItems: 12,
        description: "Path to the container. [] is the root and [1] is its second child.",
      }),
    ),
    ...container,
    remove: Type.Optional(
      Type.Array(Type.Integer({ minimum: 0 }), {
        minItems: 1,
        maxItems: 100,
        uniqueItems: true,
        description: "Original child index. Removing a reference preserves the element and its current position.",
      }),
    ),
    insert: Type.Optional(object({ index: Type.Integer({ minimum: 0 }), node: ReferenceNode })),
  },
  {
    additionalProperties: false,
    description:
      "Update a stored layout container in points and reflow it. Insert references to existing elements. Create new elements with addContent first.",
  },
);
export type UpdateLayout = Static<typeof UpdateLayout>;

export function updateLayout(
  deck: Deck,
  edit: UpdateLayout,
  measure?: TextMeasurer,
  model?: import("@ptica/core/validation").ModelValidation,
): Operation[] {
  // A host measures text only when a write commits, so an earlier edit of the text can be unmeasured here. Settle its frame before it leaves the layout.
  const before = edit.remove?.length && measure ? reflowSlide(deck, edit.slideId, measure) : [];
  for (const op of before) deck = applyOperation(deck, op).deck;
  const slide = deck.slides.find((s) => s.id === edit.slideId);
  if (!slide?.layout) throw editError("layout-required", "Specify a slide with a stored layout.");
  const fail = (message: string): never => {
    throw editError("invalid-layout", message);
  };
  const dims = (node: Static<typeof ReferenceNode> | UpdateLayout) =>
    Object.fromEntries(
      ["x", "y", "width", "height"].flatMap((key) => {
        const n = node[key as "x" | "y" | "width" | "height"];
        return n === undefined ? [] : [[key, points(n)]];
      }),
    );
  let count = 0;
  const convert = (node: Static<typeof ReferenceNode>, depth: number): FlowLayout => {
    if (++count > 1000 || depth > 12) return fail("Limit the layout to 1000 nodes and 12 levels.");
    if (node.type === "element")
      return { type: "element", elementId: node.elementId, ...dims(node), ...(node.mode ? { imageMode: node.mode } : {}) };
    return {
      type: node.type,
      ...dims(node),
      gap: points(node.gap ?? 24),
      padding: points(node.padding ?? 0),
      ...(node.widths ? { widths: node.widths } : {}),
      ...(node.columns !== undefined ? { columns: node.columns } : {}),
      children: node.children.map((n) => convert(n, depth + 1)),
    };
  };
  const path = edit.path ?? [];
  const replace = (node: FlowLayout, depth: number): FlowLayout | undefined => {
    if (node.type === "element") return fail("The path must identify a container.");
    const children = node.children.slice();
    let widths = node.widths?.slice();
    if (depth < path.length) {
      const index = path[depth]!;
      if (!children[index]) return fail("No container at the specified path.");
      const child = replace(children[index]!, depth + 1);
      if (child) children[index] = child;
      else {
        children.splice(index, 1);
        widths?.splice(index, 1);
      }
    } else {
      const remove = new Set(edit.remove ?? []);
      if ([...remove].some((i) => i >= children.length)) return fail("The remove index is outside the child range.");
      for (let i = children.length - 1; i >= 0; i--)
        if (remove.has(i)) {
          children.splice(i, 1);
          widths?.splice(i, 1);
        }
      if (edit.insert) {
        if (edit.insert.index > children.length) return fail("insert.index must be at most the number of children after removal.");
        children.splice(edit.insert.index, 0, convert(edit.insert.node, depth + 1));
        widths?.splice(edit.insert.index, 0, 1);
      }
      if (edit.widths) widths = edit.widths;
    }
    if (!children.length) return undefined;
    return {
      ...node,
      children,
      ...(widths ? { widths } : {}),
      ...(depth === path.length
        ? {
            ...dims(edit),
            ...(edit.gap !== undefined ? { gap: points(edit.gap) } : {}),
            ...(edit.padding !== undefined ? { padding: points(edit.padding) } : {}),
            ...(edit.columns !== undefined ? { columns: edit.columns } : {}),
          }
        : {}),
    };
  };
  const layout = replace(slide.layout, 0);
  const op: Operation = { type: "setSlideProps", slideId: slide.id, props: { layout: layout ?? null } };
  const working = applyOperation(deck, op).deck;
  const errors = validateDeck(working, model).filter((d) => d.severity === "error");
  if (errors.length) return fail(errors.map((error) => error.message).join(" / "));
  return [...before, op, ...reflowSlide(working, slide.id, measure)];
}
