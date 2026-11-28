/** OSで異なるファミリー名。書体やウエイトの違うUI用フォントは同一視しない。 */
const families = [
  ["游ゴシック", "Yu Gothic", "YuGothic", "游ゴシック体"],
  ["游明朝", "Yu Mincho", "YuMincho", "游明朝体"],
] as const;
const groupFor = (name: string) => families.find((names) => names.some((alias) => alias.toLowerCase() === name.trim().toLowerCase()));

/** 候補一覧の表示・重複排除用。文書の値を自動で書き換える用途には使わない。 */
export function canonicalFontFamily(name: string): string {
  return groupFor(name)?.[0] ?? name;
}

/** 指定名を優先し、別OSの同系統のファミリー名を代替候補にする。 */
export function fontFamilyNames(name: string): string[] {
  return [name, ...(groupFor(name) ?? []).filter((alias) => alias.toLowerCase() !== name.toLowerCase())];
}
