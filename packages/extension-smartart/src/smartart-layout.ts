import type { Frame } from "@ptica/core/app-api";
import { OperationError } from "@ptica/core/app-api";
import type { SmartArtCompositeLayout } from "@ptica/drawingml/diagram";
import { smartArtCompositeFrames as solveFrames } from "@ptica/drawingml/diagram";

/** Editorの利用者には従来どおり操作エラーとして返す。 */
export function smartArtCompositeFrames(layout: SmartArtCompositeLayout, count: number, frame: Frame): Map<string, Frame> {
  try {
    return solveFrames(layout, count, frame);
  } catch (error) {
    if (error instanceof RangeError) throw new OperationError("unsupported-smartart-layout", error.message);
    throw error;
  }
}
