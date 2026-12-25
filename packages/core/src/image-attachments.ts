// 画像の一部に結び付けた図形（attachedTo）を、画像の移動・拡大縮小・切り抜きの変更に追従させる。
// 範囲は元画像に対する割合で持つので、切り抜きを変えても同じ箇所を囲む。図形だけを動かしたときは範囲を付け直す。
import { locateElement, OperationError } from "./apply.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck, Frame, ImageElement, ShapeElement, SlideElement } from "./drawing-view.ts";
import type { ImageAttachment } from "./schema.ts";
import { sameJson } from "./snapshot.ts";
import { surfaces } from "./surface.ts";

const SCALE = 100000;
type Region = ImageAttachment["region"];

/** 元画像に対する範囲を、画像の枠（切り抜き後に見えている部分）の座標へ写す。回転・反転した画像は対象外。 */
export function attachedFrame(image: ImageElement, region: Region, previous: Frame): Frame {
  const { crop, frame } = image;
  const shownW = Math.max(1, SCALE - crop.left - crop.right),
    shownH = Math.max(1, SCALE - crop.top - crop.bottom);
  const x = frame.x + ((region.x - crop.left) / shownW) * frame.cx,
    y = frame.y + ((region.y - crop.top) / shownH) * frame.cy;
  return {
    ...previous,
    x: Math.round(x),
    y: Math.round(y),
    cx: Math.max(1, Math.round((region.width / shownW) * frame.cx)),
    cy: Math.max(1, Math.round((region.height / shownH) * frame.cy)),
  };
}

/** 画像の枠の座標から、元画像に対する範囲へ戻す（図形を直接動かしたときに付け直す）。 */
function attachedRegion(image: ImageElement, frame: Frame): Region {
  const { crop } = image;
  const shownW = SCALE - crop.left - crop.right,
    shownH = SCALE - crop.top - crop.bottom;
  // 両端を元画像内へ収め、画像外まで動かしても最低1単位の範囲を残す。
  const interval = (offset: number, extent: number, origin: number, size: number, cropStart: number, shown: number) => {
    const project = (value: number) => Math.round(cropStart + ((value - origin) / size) * shown);
    const start = Math.max(0, Math.min(SCALE - 1, project(offset)));
    const end = Math.max(start + 1, Math.min(SCALE, project(offset + extent)));
    return [start, end - start] as const;
  };
  const [x, width] = interval(frame.x, frame.cx, image.frame.x, image.frame.cx, crop.left, shownW);
  const [y, height] = interval(frame.y, frame.cy, image.frame.y, image.frame.cy, crop.top, shownH);
  return { x, y, width, height };
}

const transformed = (f: Frame) => f.rot !== 0 || f.flipH || f.flipV;

/** 編集の後に、結び付けた図形の枠または範囲を更新する。移動・削除と同じUndoに含める。 */
export function attachmentOperations(before: Deck, deck: Deck, surfaceIds: readonly string[]): Operation[] {
  const result: Operation[] = [];
  const visit = (elements: SlideElement[]) => {
    const siblings = new Map(elements.map((el) => [el.id, el]));
    for (const el of elements) {
      if (el.type === "group") {
        visit(el.children);
        continue;
      }
      if (el.type !== "shape" || !el.attachedTo) continue;
      const image = siblings.get(el.attachedTo.elementId);
      if (image?.type !== "image") {
        // 画像が消えたり別の階層へ移ったら、図形はその場に残して結び付けだけを外す。
        if (!locateElement(before, el.attachedTo.elementId) && !locateElement(deck, el.attachedTo.elementId))
          throw new OperationError("invalid-attachment", "Attached image not found.");
        result.push({ type: "setElementProps", elementId: el.id, props: { attachedTo: null } });
        continue;
      }
      if (transformed(image.frame)) continue;
      const old = locateElement(before, image.id)?.element as ImageElement | undefined;
      const oldShape = locateElement(before, el.id)?.element as ShapeElement | undefined;
      const imageChanged = !old || !sameJson(old.frame, image.frame) || !sameJson(old.crop, image.crop);
      const shapeMoved = oldShape !== undefined && !sameJson(oldShape.frame, el.frame);
      // 履歴には追従後の範囲と枠も含まれる。一致する枠を逆変換するとEMUの丸めが重なる。
      const expected = attachedFrame(image, el.attachedTo.region, el.frame);
      if (sameJson(expected, el.frame)) continue;
      const region =
        !imageChanged && shapeMoved && sameJson(oldShape.attachedTo, el.attachedTo)
          ? attachedRegion(image, el.frame)
          : el.attachedTo.region;
      if (!sameJson(region, el.attachedTo.region))
        result.push({ type: "setElementProps", elementId: el.id, props: { attachedTo: { ...el.attachedTo, region } } });
      const frame = region === el.attachedTo.region ? expected : attachedFrame(image, region, el.frame);
      if (!sameJson(frame, el.frame)) result.push({ type: "setElementProps", elementId: el.id, props: { frame } });
    }
  };
  for (const surface of surfaces(deck)) if (surfaceIds.includes(surface.id)) visit(surface.elements);
  return result;
}
