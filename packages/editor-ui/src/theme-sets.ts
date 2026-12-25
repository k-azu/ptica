import { DEFAULT_THEME, type Theme } from "@ptica/core/engine";

type Colors = Theme["colors"];
type Fonts = Theme["fonts"];

/** On white, the dark color and the light one behind it hold text, and the links keep a contrast of 4.5 on both grounds. */
const colors = (dk2: string, lt2: string, hlink: string, folHlink: string, accents: string): Colors => {
  const [accent1, accent2, accent3, accent4, accent5, accent6] = accents.split(" ") as [string, string, string, string, string, string];
  return { dk1: "000000", lt1: "FFFFFF", dk2, lt2, accent1, accent2, accent3, accent4, accent5, accent6, hlink, folHlink };
};
/** The sets of colors by name, in the order of their list. A new document has the first one. */
export const COLOR_SETS: ReadonlyMap<string, Colors> = new Map([
  ["標準", DEFAULT_THEME.colors],
  ["青", colors("17315C", "E6EDF7", "1F5FBF", "6B4FA0", "1F4E9E 2E86C1 5B4FB3 0E7C86 6B7A90 9A6B00")],
  ["緑", colors("173D2B", "E7F1EA", "1B6E8C", "7A5480", "1F6B45 5E8C1A 0E7C7B B07A00 8A5A3C 4A6FA5")],
  ["赤", colors("4A1F1A", "F7EBE8", "9C3524", "7A4A7E", "B03A2E D35400 B7791F 7D3C98 2E6DA4 5D6D7E")],
  ["灰色", colors("2B303B", "ECEDF0", "33627F", "6F5273", "404756 6B7280 8A6D3B 3E6E8E 7A5C7E 5B7A5B")],
  ["見分けやすい色", colors("00324F", "EAF1F5", "005C91", "8A3F6F", "0072B2 D55E00 009E73 CC79A7 E69F00 56B4E9")],
]);

const fonts = (major: string, minor = major): Fonts => ({
  major: { latin: major, eastAsian: major },
  minor: { latin: minor, eastAsian: minor },
});
/** The fonts of the headings and of the text by name. A new document has the first ones, with Latin letters of their own. */
export const FONT_SETS: ReadonlyMap<string, Fonts> = new Map([
  ["游ゴシック／游ゴシック", DEFAULT_THEME.fonts],
  ["游明朝／游ゴシック", fonts("游明朝", "游ゴシック")],
  ["メイリオ／メイリオ", fonts("メイリオ")],
  ["BIZ UDPゴシック／同じ", fonts("BIZ UDPゴシック")],
  ["Noto Sans JP／同じ", fonts("Noto Sans JP")],
]);

/** The name of the set that the document has as it is, or undefined when it has values of its own. */
export function colorSetName(own: Colors): string | undefined {
  const names = Object.keys(own) as (keyof Colors)[];
  return [...COLOR_SETS].find(([, set]) => names.every((name) => set[name] === own[name].toUpperCase()))?.[0];
}
export function fontSetName({ major, minor }: Fonts): string | undefined {
  const same = (a: Fonts["major"], b: Fonts["major"]) => a.latin === b.latin && a.eastAsian === b.eastAsian;
  return [...FONT_SETS].find(([, set]) => same(set.major, major) && same(set.minor, minor))?.[0];
}
