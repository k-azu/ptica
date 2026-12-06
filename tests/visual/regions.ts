import { PNG } from "pngjs";
import { visualBounds } from "../../packages/core/src/index.ts";
import type { Deck, SlideElement } from "../../packages/extension-office/src/model.ts";
import { assertSameSize, comparePixels } from "./compare.ts";

export interface ImageRegion {
  elementId: string;
  x: number;
  y: number;
  width: number;
  height: number;
}

/** 描画後の DOM に追従させず、文書の固定座標を検査する。移動・欠落を見逃さないため。 */
export function slideRegions(deck: Deck, slideIndex: number, width: number): ImageRegion[] {
  const scale = width / deck.slideSize.cx;
  const result: ImageRegion[] = [];
  function visit(el: SlideElement, ancestors: Extract<SlideElement, { type: "group" }>[]) {
    if (el.type === "group") {
      for (const child of el.children) visit(child, [...ancestors, el]);
      return;
    }
    const root = ancestors.reduceRight<SlideElement>((child, parent) => ({ ...parent, children: [child] }), el);
    const b = visualBounds(root);
    const padding = 2;
    result.push({
      elementId: el.id,
      x: b.x * scale - padding,
      y: b.y * scale - padding,
      width: b.cx * scale + padding * 2,
      height: b.cy * scale + padding * 2,
    });
  }
  for (const el of deck.slides[slideIndex]!.elements) visit(el, []);
  return result;
}

export function compareRegions(ours: PNG, reference: PNG, regions: ImageRegion[], tolerance: number, distance: 0 | 1 = 0) {
  assertSameSize([ours.width, ours.height], [reference.width, reference.height], "画像サイズ");
  return regions.map((region) => {
    const left = Math.max(0, Math.floor(region.x));
    const top = Math.max(0, Math.floor(region.y));
    const right = Math.min(ours.width, Math.ceil(region.x + region.width));
    const bottom = Math.min(ours.height, Math.ceil(region.y + region.height));
    if (![left, top, right, bottom].every(Number.isFinite) || right <= left || bottom <= top) {
      return { ...region, ratio: null, rawRatio: null, passed: false, issue: "領域が画像内にないため検証できません" };
    }
    const crop = (png: PNG) => {
      const out = new PNG({ width: right - left, height: bottom - top });
      PNG.bitblt(png, out, left, top, out.width, out.height, 0, 0);
      return out;
    };
    const { ratio, rawRatio } = comparePixels(crop(ours), crop(reference), distance);
    return {
      ...region,
      ratio,
      rawRatio,
      passed: ratio <= tolerance,
      issue: ratio <= tolerance ? null : "要素領域の画素差が許容値を超えました",
    };
  });
}

export type RegionReport = ReturnType<typeof compareRegions>[number];
