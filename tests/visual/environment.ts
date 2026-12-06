import { execFileSync } from "node:child_process";
import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";
import { isChartElement } from "@ptica/extension-chart";
import { isElementVisible, masterGraphics, resolvedTextBody } from "../../packages/core/src/index.ts";
import { type Deck, type SlideElement, slideTheme, type TextBody } from "../../packages/extension-office/src/model.ts";
import type { FontMetrics } from "../../packages/extension-office/src/renderer.ts";
import { fontName, splitByScript } from "../../packages/renderer/src/style.ts";
import { readFontFile } from "./font-tables.ts";

export const hash = (data: Uint8Array | string) => createHash("sha256").update(data).digest("hex");

/** 別フォントへの代替を、対象フォントを測れたことにしない。 */
export function assertRequiredFonts(fonts: ReturnType<typeof fontEnvironment>, required: string[]): void {
  for (const name of required) {
    const match = fonts.find((f) => f.requested === name);
    if (!match || "error" in match || !match.family?.split(",").some((alias) => alias.trim().toLowerCase() === name.toLowerCase())) {
      throw new Error(`比較に必要なフォントを確認できません: ${name}`);
    }
  }
}

/** fontconfig の選択結果。文字ごとのフォールバックは別途実機で確認する。 */
export function fontEnvironment(deck: Deck, config: string, additional: readonly string[] = []) {
  return [...new Set([...fontNames(deck), ...additional])].map((requested) => {
    try {
      const [family, file] = execFileSync("fc-match", ["-f", "%{family}\n%{file}\n", requested], {
        encoding: "utf8",
        env: { ...process.env, FONTCONFIG_FILE: config },
        timeout: 10000,
      })
        .trim()
        .split("\n");
      if (!file) throw new Error("フォントファイルを取得できません");
      return { requested, family, fileSha256: hash(readFileSync(file)) };
    } catch {
      return { requested, error: "fontconfig によるフォントの確認は未実施です" };
    }
  });
}

export function fontNames(deck: Deck): string[] {
  const names = new Set(Object.values(deck.theme.fonts).flatMap((fonts) => Object.values(fonts)));
  function collect(value: unknown): void {
    if (!value || typeof value !== "object") return;
    if ("kind" in value && value.kind === "name" && "value" in value && typeof value.value === "string") names.add(value.value);
    for (const child of Object.values(value)) collect(child);
  }
  collect(deck.slides);
  for (const use of fontUsage(deck)) names.add(use.family);
  return [...names].sort();
}

export interface FontUse {
  family: string;
  slideId: string;
  elementId: string;
  purpose: "glyph" | "metrics" | "bullet" | "chart";
}

/** 表示する本文と行高の指定を記録する。文字ごとの実際のフォールバックを確定するものではない。 */
export function fontUsage(deck: Deck): FontUse[] {
  const uses = new Map<string, FontUse>();
  for (const slide of deck.slides) {
    const theme = slideTheme(deck, slide);
    const add = (family: string, elementId: string, purpose: FontUse["purpose"]) => {
      const use = { family, slideId: slide.id, elementId, purpose };
      uses.set(JSON.stringify(use), use);
    };
    const body = (id: string, text: TextBody) => {
      for (const p of resolvedTextBody(text).paragraphs) {
        const first = p.inlines[0]?.style ?? p.endStyle;
        add(fontName(first.fonts.eastAsian, "eastAsian", theme), id, "metrics");
        const tail = p.inlines.at(-1);
        const end = tail?.type === "text" && tail.text ? tail.style : p.endStyle;
        add(fontName(end.fonts.latin, "latin", theme), id, "metrics");
        for (const inline of p.inlines)
          if (inline.type === "text")
            for (const { script } of splitByScript(inline.text)) add(fontName(inline.style.fonts[script], script, theme), id, "glyph");
        if (p.bullet.kind === "char" || p.bullet.kind === "number")
          add(fontName(p.bullet.font ?? first.fonts.latin, "latin", theme), id, "bullet");
      }
    };
    const visit = (elements: SlideElement[]) => {
      for (const el of elements) {
        if (!isElementVisible(deck, el)) continue;
        if (el.type === "group") visit(el.children);
        else if (el.type === "shape" && el.text) body(el.id, el.text);
        else if (el.type === "table") for (const cell of el.cells) body(cell.id, cell.text);
        else if (isChartElement(el)) for (const family of Object.values(theme.fonts.minor)) add(family, el.id, "chart");
      }
    };
    visit([...masterGraphics(deck, slide), ...slide.elements]);
  }
  return [...uses.values()];
}

export function fontEvidence(deck: Deck, fonts: ReturnType<typeof fontEnvironment>) {
  const usage = fontUsage(deck);
  return fonts.map((font) => {
    const usedBy = usage.filter((use) => use.family === font.requested);
    const available = !("error" in font) && !!font.family?.split(",").some((n) => n.trim().toLowerCase() === font.requested.toLowerCase());
    return { ...font, available, usedBy, active: usedBy.length > 0 };
  });
}

/**
 * 文書のフォントについて、fontconfig が選ぶフォントファイルから OS/2 の usWin の上下の高さを読む。
 * Windows のブラウザはこの値をフォントの寸法として報告する。Linux の Chromium は hhea の値を使うので、
 * 比較ではこれを renderSlide の fontMetrics に渡し、Windows のブラウザと同じ条件で描く。
 * 指定の名前のフォントが見つからなければ含めない（代わりのフォントは、ブラウザが報告する寸法で描く）。
 */
export function fileFontMetrics(deck: Deck, config: string): Record<string, FontMetrics> {
  const out: Record<string, FontMetrics> = {};
  for (const requested of fontNames(deck)) {
    try {
      const [family, file, index] = execFileSync("fc-match", ["-f", "%{family}\n%{file}\n%{index}\n", requested], {
        encoding: "utf8",
        env: { ...process.env, FONTCONFIG_FILE: config },
        timeout: 10000,
      })
        .trim()
        .split("\n");
      if (!file || !family?.split(",").some((name) => name.trim().toLowerCase() === requested.toLowerCase())) continue;
      const face = readFontFile(file)[Number(index) || 0];
      if (face) {
        const typoHeight = face.typo.ascent + face.typo.descent + face.typo.lineGap;
        out[requested] = {
          ascent: face.win.ascent,
          descent: face.win.descent,
          lineGap: face.hhea.lineGap,
          lineHeight: face.typo.useTypoMetrics ? typoHeight : Math.max(face.win.ascent + face.win.descent, typoHeight),
        };
      }
    } catch {
      // fontconfig が使えない環境では、ブラウザが報告する寸法で描く。
    }
  }
  return out;
}
