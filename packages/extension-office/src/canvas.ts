import { moveShapeAdjustment, shapeAdjustmentHandles } from "@ptica/core/app-api";
import { loadDocument, saveDocument } from "./document.ts";
import { officeOptions } from "./renderer.ts";

/** Officeの作業用モデルをCanvasで編集・描画・コピーするためのオプション。 */
export const officeCanvasOptions = {
  adjustments: { handles: shapeAdjustmentHandles, move: moveShapeAdjustment },
  configureRendering: officeOptions,
  documentCodec: { loadDocument, saveDocument },
};
