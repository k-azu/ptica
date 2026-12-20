import { defineCommand, ExtensionRegistry, locateElement, OperationError, setTableCellProps } from "@ptica/core/app-api";
import { chartExtension } from "@ptica/extension-chart";
import { smartArtExtension } from "@ptica/extension-smartart";
import type { SlideExtension } from "@ptica/sdk";
import Type from "typebox";
import { type Deck, validateDeck } from "./app-api.ts";
import { geometryOptions, geometryProperties, officeFill, resolveOfficeDrawing, storeOfficeDrawing } from "./drawing.ts";
import { Fill } from "./schema.ts";
import { capabilities, validation } from "./validation.ts";

const fillTarget = Type.Union([
  Type.Object({ elementId: Type.String() }, { additionalProperties: false }),
  Type.Object({ elementId: Type.String(), cellId: Type.String() }, { additionalProperties: false }),
  Type.Object({ slideId: Type.String() }, { additionalProperties: false }),
]);
const fillInput = Type.Object({ target: fillTarget, fill: Fill }, { additionalProperties: false });
const geometryInput = Type.Object({ elementId: Type.String(), shape: geometryOptions }, { additionalProperties: false });
const officeModel = ExtensionRegistry.combine(
  chartExtension.model,
  smartArtExtension.model,
  new ExtensionRegistry({
    commands: [
      defineCommand({
        name: "office.setGeometry",
        description: "Set a shape outline or an image crop shape.",
        schema: geometryInput,
        execute(deck, { elementId, shape }) {
          const el = locateElement(deck, elementId)?.element;
          if (el?.type !== "shape" && el?.type !== "image")
            throw new OperationError(el ? "invalid-target" : "not-found", "Specify a shape or image.");
          return [{ type: "setElementProps", elementId, props: geometryProperties(el, shape) }];
        },
      }),
      defineCommand({
        name: "office.setFill",
        description: "Set an Office fill on a shape, table cell, or slide background.",
        schema: fillInput,
        execute(deck, { target, fill: paint }) {
          const fill = officeFill(paint);
          if ("slideId" in target) return [{ type: "setSlideProps", slideId: target.slideId, props: { background: fill } }];
          if ("cellId" in target) return setTableCellProps(deck, target.elementId, target.cellId, { fill });
          return [{ type: "setElementProps", elementId: target.elementId, props: { fill } }];
        },
      }),
    ],
  }),
);
// The type of the bundle names the SDK's types. An inferred type would spell out those of @ptica/ooxml in the
// declarations, which a host that installs only this package and the SDK cannot resolve.
type Drawing = NonNullable<SlideExtension<Deck>["drawing"]>;
type Complete<T> = { [K in keyof T]-?: Exclude<T[K], undefined> };
/**
 * The Office extension for createSlideSdk, without rendering: Node.js hosts use it as it is. A host that renders slides
 * passes officeRenderExtension of @ptica/extension-office/renderer to createRenderSdk instead.
 */
export const officeExtension: SlideExtension<Deck> & {
  drawing: Complete<Drawing> & { diagnosticReuse: Complete<NonNullable<Drawing["diagnosticReuse"]>> };
} = {
  id: "ptica.office",
  model: officeModel,
  import: { ...chartExtension.import, ...smartArtExtension.import },
  export: { ...chartExtension.export, ...smartArtExtension.export },
  drawing: {
    capabilities,
    validate: validateDeck,
    // 本文とその画像参照は保存用と描画用で同じ。既存の本文だけを置き換えても、Office の形状・塗りの診断は変わらない。
    diagnosticReuse: {
      validate: validateDeck,
      resolve: resolveOfficeDrawing,
      preservesDiagnostics: (operations) => operations.every((op) => op.type === "replaceText"),
      // validateDeck is the core validation with this model, and resolveOfficeDrawing maps each slide on its own.
      model: validation,
    },
    store: storeOfficeDrawing,
    resolve: resolveOfficeDrawing,
  },
};
