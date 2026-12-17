import { type Fill, resolveColor, type Theme } from "@ptica/core/app-api";
import { gradientStops } from "./gradient-stops.ts";
import { pathGradientMarkup } from "./path-gradient.ts";
import { pathGradientGeometry } from "./pattern.ts";

type Gradient = Extract<Fill, { kind: "gradient" }>;
const escapeAttr = (value: string) =>
  value.replace(/[&<>"']/gu, (ch) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[ch]!);

/** DrawingML scaled gradients scale the direction vector by the reference box dimensions. */
export function gradientDirection(fill: Gradient, width: number, height: number): { x: number; y: number } {
  const angle = ((fill.angle / 60000) * Math.PI) / 180;
  const x = Math.cos(angle) * (fill.scaled && width > 0 ? width : 1);
  const y = Math.sin(angle) * (fill.scaled && height > 0 ? height : 1);
  const length = Math.hypot(x, y);
  return length > 0 ? { x: x / length, y: y / length } : { x: 1, y: 0 };
}

/** Use plain SVG/CSS gradients when there is no tileRect or flip; otherwise build a tile. */
export function hasGradientTile(fill: Gradient): boolean {
  return !!fill.tileRect || (fill.flip !== undefined && fill.flip !== "none");
}

/** Interpolate in reference-box coordinates before tiling so circles stay circular. */
export function gradientFillTile(
  fill: Gradient,
  theme: Theme,
  width: number,
  height: number,
  prefix: string,
  outline?: (width: number, height: number) => string,
): { svg: string; x: number; y: number; width: number; height: number } {
  const safePrefix = escapeAttr(prefix);
  const rect = fill.tileRect;
  let w = width * (1 - ((rect?.left ?? 0) + (rect?.right ?? 0)) / 100000);
  let h = height * (1 - ((rect?.top ?? 0) + (rect?.bottom ?? 0)) / 100000);
  // Degenerate tile rects are preserved in data and diagnosed on import.
  const usable = w > 0 && h > 0;
  if (!usable) {
    w = width;
    h = height;
  }
  const columns = fill.flip?.includes("x") ? 2 : 1;
  const rows = fill.flip?.includes("y") ? 2 : 1;
  const stops = gradientStops(fill.stops, theme, fill.path ? "path" : "linear")
    .map(
      (s) =>
        `<stop offset="${s.position / 100000}" stop-color="#${escapeAttr(resolveColor(s.color, theme))}" stop-opacity="${(s.color.alpha ?? 100000) / 100000}"/>`,
    )
    .join("");
  let content = fill.path ? pathGradientMarkup(fill, theme, w, h, outline?.(w, h), `${prefix}-mesh`) : undefined;
  if (content === undefined) {
    const id = `${safePrefix}-tile`;
    let gradient: string;
    if (fill.path) {
      const { cx, cy, fx, fy, radius } = pathGradientGeometry(fill.path, w, h);
      gradient = `<radialGradient id="${id}" gradientUnits="userSpaceOnUse" color-interpolation="sRGB" cx="${cx}" cy="${cy}" fx="${fx}" fy="${fy}" r="${radius}">${stops}</radialGradient>`;
    } else {
      const direction = gradientDirection(fill, w, h);
      const extent = Math.abs(w * direction.x) + Math.abs(h * direction.y);
      const dx = (direction.x * extent) / 2,
        dy = (direction.y * extent) / 2;
      gradient = `<linearGradient id="${id}" gradientUnits="userSpaceOnUse" color-interpolation="sRGB" x1="${w / 2 - dx}" y1="${h / 2 - dy}" x2="${w / 2 + dx}" y2="${h / 2 + dy}">${stops}</linearGradient>`;
    }
    content = `<defs>${gradient}</defs><rect width="${w}" height="${h}" fill="url(#${id})"/>`;
  }
  const tiles: string[] = [];
  // Reuse the same inner SVG definition and mirror adjacent tiles.
  for (let row = 0; row < rows; row++)
    for (let column = 0; column < columns; column++) {
      tiles.push(
        `<use href="#${safePrefix}-content" transform="translate(${column * w + (column ? w : 0)} ${row * h + (row ? h : 0)}) scale(${column ? -1 : 1} ${row ? -1 : 1})"/>`,
      );
    }
  return {
    svg: `<svg xmlns="http://www.w3.org/2000/svg" width="${w * columns}" height="${h * rows}" viewBox="0 0 ${w * columns} ${h * rows}"><defs><svg id="${safePrefix}-content" width="${w}" height="${h}" overflow="hidden">${content}</svg></defs>${tiles.join("")}</svg>`,
    x: usable ? (width * (rect?.left ?? 0)) / 100000 : 0,
    y: usable ? (height * (rect?.top ?? 0)) / 100000 : 0,
    width: w * columns,
    height: h * rows,
  };
}
