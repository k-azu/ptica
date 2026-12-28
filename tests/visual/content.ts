import type { PNG } from "pngjs";
import { assertSameSize } from "./compare.ts";

export interface MissingContent {
  missingFrom: "web" | "reference";
  x: number;
  y: number;
  width: number;
  height: number;
  pixels: number;
}

const SEARCH_RADIUS_PX = 4;
const MIN_CONTRAST = 24;
/** The share of its contrast that the other picture must lack. A sharp line that is spread over two pixels lacks about half. */
const MISSING_SHARE = 0.7;
const MIN_LACK = MIN_CONTRAST * MISSING_SHARE;
/** On 119 compared slides noise reached 7 connected pixels. The smallest loss had 12, one hidden character. */
const MIN_PIXELS = 8;

export function findMissingContent(ours: PNG, reference: PNG): MissingContent[] {
  assertSameSize([ours.width, ours.height], [reference.width, reference.height], "画像サイズ");
  const a = toYiq(ours);
  const b = toYiq(reference);
  return [
    ...connectedAreas(pixelsWithoutCounterpart(a, b)).map((area) => ({ missingFrom: "reference" as const, ...area })),
    ...connectedAreas(pixelsWithoutCounterpart(b, a)).map((area) => ({ missingFrom: "web" as const, ...area })),
  ].sort((p, q) => q.pixels - p.pixels);
}

interface Raster<T> {
  width: number;
  height: number;
  values: T;
}

function toYiq({ width, height, data }: PNG): Raster<Float32Array> {
  const values = new Float32Array(width * height * 3);
  for (let from = 0, to = 0; from < data.length; from += 4) {
    const r = data[from]!;
    const g = data[from + 1]!;
    const b = data[from + 2]!;
    values[to++] = 0.299 * r + 0.587 * g + 0.114 * b;
    values[to++] = 0.596 * r - 0.274 * g - 0.322 * b;
    values[to++] = 0.211 * r - 0.523 * g + 0.312 * b;
  }
  return { width, height, values };
}

function pixelsWithoutCounterpart(picture: Raster<Float32Array>, other: Raster<Float32Array>): Raster<Uint8Array> {
  const { width, height, values } = picture;
  const marked = new Uint8Array(width * height);
  for (let at = 0; at < values.length; at++) {
    const value = values[at]!;
    if (Math.abs(value - other.values[at]!) < MIN_LACK) continue;
    const pixel = Math.floor(at / 3);
    const x = pixel % width;
    const y = Math.floor(pixel / width);
    let [low, high, otherLow, otherHigh] = [value, value, Infinity, -Infinity];
    for (let row = Math.max(0, y - SEARCH_RADIUS_PX); row <= Math.min(height - 1, y + SEARCH_RADIUS_PX); row++)
      for (let column = Math.max(0, x - SEARCH_RADIUS_PX); column <= Math.min(width - 1, x + SEARCH_RADIUS_PX); column++) {
        const near = (row * width + column) * 3 + (at % 3);
        const own = values[near]!;
        const others = other.values[near]!;
        if (own < low) low = own;
        if (own > high) high = own;
        if (others < otherLow) otherLow = others;
        if (others > otherHigh) otherHigh = others;
      }
    const contrast = Math.max(high - value, value - low);
    const lacking = Math.max(otherLow - value, value - otherHigh);
    if (contrast >= MIN_CONTRAST && lacking >= contrast * MISSING_SHARE) marked[pixel] = 1;
  }
  return { width, height, values: marked };
}

/** PowerPoint dithers large fills with isolated pixels. They must not add up, so only touching pixels form an area. */
function connectedAreas({ width, height, values }: Raster<Uint8Array>): Omit<MissingContent, "missingFrom">[] {
  const pending = values.slice();
  const areas: Omit<MissingContent, "missingFrom">[] = [];
  for (let start = pending.indexOf(1); start >= 0; start = pending.indexOf(1, start + 1)) {
    const stack = [start];
    pending[start] = 0;
    let [pixels, left, top, right, bottom] = [0, width, height, 0, 0];
    for (let pixel = stack.pop(); pixel !== undefined; pixel = stack.pop()) {
      const x = pixel % width;
      const y = Math.floor(pixel / width);
      pixels++;
      left = Math.min(left, x);
      right = Math.max(right, x);
      top = Math.min(top, y);
      bottom = Math.max(bottom, y);
      for (let row = Math.max(0, y - 1); row <= Math.min(height - 1, y + 1); row++)
        for (let column = Math.max(0, x - 1); column <= Math.min(width - 1, x + 1); column++) {
          const near = row * width + column;
          if (!pending[near]) continue;
          pending[near] = 0;
          stack.push(near);
        }
    }
    if (pixels >= MIN_PIXELS) areas.push({ x: left, y: top, width: right - left + 1, height: bottom - top + 1, pixels });
  }
  return areas;
}
