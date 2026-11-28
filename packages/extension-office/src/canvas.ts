import { loadDocument, saveDocument } from "./document.ts";
import { officeOptions } from "./renderer.ts";
import { moveShapeAdjustment, shapeAdjustmentHandles } from "./shape-adjustments.ts";

/** Officeの作業用モデルをCanvasで編集・描画・コピーするためのオプション。 */
export const officeCanvasOptions = {
  adjustments: { handles: shapeAdjustmentHandles, move: moveShapeAdjustment },
  configureRendering: officeOptions,
  documentCodec: { loadDocument, saveDocument },
};
