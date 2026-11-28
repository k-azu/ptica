import type { Bullet, Paragraph } from "./drawing-view.ts";

/** 番号付きの段落の番号。同じレベル・同じ形式の番号付き段落が続く間は番号を進める。 */
export function bulletNumbers(paragraphs: Paragraph[]): (string | undefined)[] {
  const counters = new Map<number, { scheme: string; n: number }>();
  return paragraphs.map((p) => {
    for (const level of [...counters.keys()]) if (level > p.level) counters.delete(level);
    if (p.bullet.kind !== "number") {
      counters.delete(p.level);
      return undefined;
    }
    const prev = counters.get(p.level);
    const n = prev && prev.scheme === p.bullet.scheme && !p.bullet.restart ? prev.n + 1 : p.bullet.startAt;
    counters.set(p.level, { scheme: p.bullet.scheme, n });
    return formatNumber(n, p.bullet.scheme);
  });
}

function formatNumber(n: number, scheme: Extract<Bullet, { kind: "number" }>["scheme"]): string {
  switch (scheme) {
    case "arabicPeriod":
      return `${n}.`;
    case "arabicParenR":
      return `${n})`;
    case "romanUcPeriod":
      return `${roman(n)}.`;
    case "romanLcPeriod":
      return `${roman(n).toLowerCase()}.`;
    case "alphaUcPeriod":
      return `${alpha(n)}.`;
    case "alphaLcPeriod":
      return `${alpha(n).toLowerCase()}.`;
    case "circleNumDbPlain":
      return n <= 20
        ? String.fromCodePoint(0x2460 + n - 1)
        : n <= 35
          ? String.fromCodePoint(0x3251 + n - 21)
          : n <= 50
            ? String.fromCodePoint(0x32b1 + n - 36)
            : `${n}`;
  }
}

function roman(n: number): string {
  const table: [number, string][] = [
    [1000, "M"],
    [900, "CM"],
    [500, "D"],
    [400, "CD"],
    [100, "C"],
    [90, "XC"],
    [50, "L"],
    [40, "XL"],
    [10, "X"],
    [9, "IX"],
    [5, "V"],
    [4, "IV"],
    [1, "I"],
  ];
  let out = "";
  for (const [v, s] of table) {
    while (n >= v) {
      out += s;
      n -= v;
    }
  }
  return out;
}

function alpha(n: number): string {
  let out = "";
  while (n > 0) {
    n--;
    out = String.fromCharCode(65 + (n % 26)) + out;
    n = Math.floor(n / 26);
  }
  return out;
}
