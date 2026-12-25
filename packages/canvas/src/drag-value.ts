import { EMU_PER_CM } from "@ptica/core/app-api";
import type { DragValue } from "@ptica/interaction";

/** A length as the format panel shows it, without a sign on a zero. */
export const centimeters = (emu: number) => `${(Math.round((emu * 10) / EMU_PER_CM) / 10 + 0).toFixed(1)} cm`;

/** What a drag changes, with the names and units of the format panel. */
export function valueText(value: DragValue): string {
  const parts = (...named: [string, number | undefined][]) =>
    named.flatMap(([name, emu]) => (emu === undefined ? [] : [`${name} ${centimeters(emu)}`])).join("\u3000");
  if (value.kind === "position") return parts(["X", value.x], ["Y", value.y]);
  if (value.kind === "size") return parts(["W", value.cx], ["H", value.cy]);
  return `${Number((value.rot / 60000).toFixed(1))}°`;
}
