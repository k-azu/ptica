import { ExtensionRegistry, locateElement, setTableCellProps } from "@ptica/core/app-api";
import { smartArtTextIds } from "@ptica/extension-smartart";
import type { SlideExtension } from "@ptica/sdk";
import Type, { type Static } from "typebox";
import { validateDeck } from "./app-api.ts";
import { geometryOptions, geometryProperties, officeFill, resolveOfficeDrawing, storeOfficeDrawing } from "./drawing.ts";
import { officeExport, officeImport } from "./pptx-profile.ts";
import { Fill } from "./schema.ts";
import { validation } from "./validation.ts";

const fillTarget = Type.Union([
  Type.Object({ elementId: Type.String() }, { additionalProperties: false }),
  Type.Object({ elementId: Type.String(), cellId: Type.String() }, { additionalProperties: false }),
  Type.Object({ slideId: Type.String() }, { additionalProperties: false }),
]);
const fillInput = Type.Object({ target: fillTarget, fill: Fill }, { additionalProperties: false });
const geometryInput = Type.Object({ elementId: Type.String(), shape: geometryOptions }, { additionalProperties: false });
function officeModel(form: "stored" | "drawing") {
  return ExtensionRegistry.combine(
    officeExport.extensions!,
    new ExtensionRegistry({
      commands: [
        {
          name: "office.setGeometry",
          description: "Set a shape outline or an image crop shape.",
          schema: geometryInput,
          execute(deck, input) {
            const { elementId, shape } = input as Static<typeof geometryInput>;
            const el = locateElement(deck, elementId)?.element;
            if (el?.type !== "shape" && el?.type !== "image") throw new Error("Specify a shape or image.");
            return [{ type: "setElementProps", elementId, props: geometryProperties(el, shape, form) }];
          },
        },
        {
          name: "office.setFill",
          description: "Set an Office fill on a shape, table cell, or slide background.",
          schema: fillInput,
          execute(deck, input) {
            const { target, fill: paint } = input as Static<typeof fillInput>,
              fill = form === "stored" ? officeFill(paint) : paint;
            if ("slideId" in target) return [{ type: "setSlideProps", slideId: target.slideId, props: { background: fill } }];
            if ("cellId" in target) return setTableCellProps(deck, target.elementId, target.cellId, { fill });
            return [{ type: "setElementProps", elementId: target.elementId, props: { fill } }];
          },
        },
      ],
    }),
  );
}
/** 解決済みのOffice文書を直接編集するホスト用。 */
export const officeDrawingModel = officeModel("drawing");
/**
 * The Office extension for createSlideSdk, without rendering: Node.js hosts use it as it is. A host that renders slides
 * adds the renderers of @ptica/extension-office/renderer: { ...officeExtension, renderers: createOfficeRenderers() }.
 */
export const officeExtension = {
  id: "ptica.office",
  model: officeModel("stored"),
  diagramTextIds: smartArtTextIds,
  import: officeImport,
  export: officeExport,
  drawing: {
    profile: "office",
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
} satisfies SlideExtension;
export { officeFill, resolveOfficeDrawing, storeOfficeDrawing } from "./drawing.ts";
