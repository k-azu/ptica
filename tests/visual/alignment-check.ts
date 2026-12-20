import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { parseArgs } from "node:util";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type Inline,
  TEXT_VERTICAL_MODES,
} from "@ptica/extension-office/model";
import type { refreshTextLayout } from "@ptica/renderer/adapter";
import type { domFromTextPosition, textPositionFromDom } from "@ptica/renderer/engine";
import { build } from "esbuild";
import { exportPptx } from "../fixtures/office-sdk.ts";
import { compareAnchor } from "./anchors.ts";
import { preparePage } from "./browser.ts";
import type { PdfTextItem } from "./compare.ts";
import { assertRequiredFonts, fileFontMetrics, fontEnvironment, hash } from "./environment.ts";
import { deck as fidelity } from "./fidelity-deck.ts";
import { deck as fontDeck } from "./fonts-deck.ts";
import { referencePolicy } from "./reference-policy.ts";

declare global {
  interface Window {
    alignmentTest: {
      refreshTextLayout: typeof refreshTextLayout;
      domFromTextPosition: typeof domFromTextPosition;
      textPositionFromDom: typeof textPositionFromDom;
    };
  }
}

import { checkArgs, measurementFonts, test } from "../playwright/fixtures.ts";

test.use({ launchOptions: measurementFonts, deviceScaleFactor: 1 });
test("alignment-check", async ({ page }) => {
  // 通常の中央揃えはブラウザの全幅文字列を独立した期待値とする。
  // --powerpoint はデスクトップ版参照から保存した座標との回帰も検査する（同じフォントが必要）。
  // --web-reference を付けた場合はWeb版の参考結果も表示するが、合否には含めない。

  const { values } = parseArgs({ args: checkArgs(), options: { powerpoint: { type: "boolean" }, "web-reference": { type: "boolean" } } });
  if (values["web-reference"] && !values.powerpoint) throw new Error("--web-reference には --powerpoint も指定してください");
  const deck = createEmptyDeck();
  deck.theme.fonts.minor = { latin: "Liberation Serif", eastAsian: "Liberation Sans" };
  const px = (n: number) => Math.round(n * 9525);
  for (const vertical of TEXT_VERTICAL_MODES) {
    for (const align of ["left", "center", "right", "justify"] as const) {
      for (const size of [1400, 1800, 2400]) {
        for (const context of ["end", "break", "nowrap"] as const) {
          const run = (text: string) =>
            createTextRun(text, {
              size,
              ...(vertical === "horz"
                ? {}
                : {
                    fonts: {
                      latin: { kind: "name", value: "Liberation Serif" },
                      eastAsian: { kind: "name", value: "IPAGothic" },
                    } as const,
                  }),
            });
          const inlines: Inline[] = [run("AB。")];
          if (context === "break") inlines.push({ type: "break", style: run("").style }, run("C😀éD。"));
          if (context === "nowrap") inlines.unshift(run("ABCDEFGHIJKLMNO"));
          const id = `${vertical}-${align}-${size}-${context}`;
          const inline = context === "nowrap" ? 100 : 400;
          deck.slides.push(
            createSlide(id, [
              createTextBox(
                id,
                createFrame(px(40), px(40), px(vertical === "horz" ? inline : 200), px(vertical === "horz" ? 200 : inline)),
                createTextBody([createParagraph(inlines, { align, endStyle: run("").style })], { wrap: context !== "nowrap", vertical }),
              ),
            ]),
          );
        }
      }
    }
  }
  await preparePage(page);
  const bridge = await build({
    stdin: {
      contents: [
        'import { refreshTextLayout } from "@ptica/renderer/adapter";',
        'import { domFromTextPosition, textPositionFromDom } from "@ptica/renderer/engine";',
        "window.alignmentTest = { refreshTextLayout, domFromTextPosition, textPositionFromDom };",
      ].join("\n"),
      resolveDir: fileURLToPath(new URL("../../", import.meta.url)),
    },
    bundle: true,
    platform: "browser",
    write: false,
  });
  await page.addScriptTag({ content: bridge.outputFiles[0]!.text });
  for (const width of [1280, 640]) {
    await page.evaluate(([deck, width]) => window.ptica.renderDeck(deck, {}, width), [deck, width] as const);
    await page.evaluate(() => {
      const { refreshTextLayout, domFromTextPosition, textPositionFromDom } = window.alignmentTest;
      const check = (ok: boolean, message: string) => {
        if (!ok) throw new Error(message);
      };
      for (const p of document.querySelectorAll<HTMLElement>(".cx-p")) {
        const root = p.parentElement!;
        const before = p.textContent;
        const markup = p.innerHTML;
        refreshTextLayout(p);
        check(p.textContent === before, "再計測で文字が変わりました");
        check(p.innerHTML === markup, "再計測で補正が累積しました");
        const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
        let length = 0;
        for (let n = walker.nextNode(); n; n = walker.nextNode()) {
          if (!n.parentElement?.closest("[data-hang], [data-end]")) length += n.textContent!.length;
        }
        length += p.querySelectorAll("br").length;
        for (let i = 0; i <= length; i++) {
          const point = domFromTextPosition(root, i);
          check(textPositionFromDom(root, point.node, point.offset) === i, `文書位置の往復に失敗: ${i}`);
        }
        const bounds = () => {
          const result: { x: number; y: number }[] = [];
          const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
          const range = document.createRange();
          for (let node = walker.nextNode() as Text | null; node; node = walker.nextNode() as Text | null) {
            if (node.parentElement?.closest("[data-hang], [data-end]")) continue;
            for (let i = 0; i < node.length; i++) {
              range.setStart(node, i);
              range.setEnd(node, i + 1);
              const rect = range.getBoundingClientRect();
              result.push({ x: rect.left, y: rect.top });
            }
          }
          return result;
        };
        const corrected = bounds();
        // 行に収まる句読点と折り返さない文は、句読点を普通の文字として中央に揃えた位置に一致する。
        for (const fragment of p.querySelectorAll("[data-align-fragment]")) fragment.replaceWith(...fragment.childNodes);
        for (const mark of p.querySelectorAll<HTMLElement>("[data-hang-mark]")) mark.style.letterSpacing = "";
        const checkBounds = (message: string) =>
          bounds().forEach((rect, i) => {
            const expected = corrected[i]!;
            check(
              Math.abs(rect.x - expected.x) < 0.05 && Math.abs(rect.y - expected.y) < 0.05,
              `${p.closest(".cx-element")?.getAttribute("data-element-id")}: ${message}: ${JSON.stringify({ expected, actual: rect })}`,
            );
          });
        checkBounds("全幅の文字列の揃えと不一致");
        // 編集開始時は末尾の句読点の幅が戻る。再計測しても二重に左へ動かさない。
        refreshTextLayout(root);
        checkBounds("編集時の補正が二重");
      }
    });
  }
  console.log("文字の揃えの回帰テスト: 7方向 × 4揃え × 3文字サイズ × 3条件 × 2倍率、文字・文書位置の保持と再計測で合格");

  if (values.powerpoint) {
    // 行内の句読点の幅は、装飾用の空白を持たない通常の文字列を独立した期待値にする。
    const proportional = createEmptyDeck();
    for (const font of ["Meiryo", "Meiryo UI"]) {
      for (const align of ["left", "center", "right", "justify"] as const) {
        for (const characterSpacing of [0, 150]) {
          const run = createTextRun("AB。CD、EF。", {
            size: 1800,
            characterSpacing,
            fonts: { latin: { kind: "name", value: font }, eastAsian: { kind: "name", value: font } },
          });
          const id = `${font}-${align}-${characterSpacing}`;
          proportional.slides.push(
            createSlide(id, [
              createTextBox(
                id,
                createFrame(px(40), px(40), px(400), px(200)),
                createTextBody([createParagraph([run], { align, endStyle: run.style })]),
              ),
            ]),
          );
        }
      }
    }
    assertRequiredFonts(fontEnvironment(proportional, fileURLToPath(new URL("./fonts.conf", import.meta.url))), ["Meiryo", "Meiryo UI"]);
    await page.evaluate((deck) => window.ptica.renderDeck(deck, {}, 1280), proportional);
    await page.evaluate(() => {
      for (const p of document.querySelectorAll<HTMLElement>(".cx-p")) {
        const bounds = () => {
          const result: number[] = [];
          const range = document.createRange();
          const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
          for (let node = walker.nextNode() as Text | null; node; node = walker.nextNode() as Text | null) {
            if (node.parentElement?.closest("[data-end], [data-hang]")) continue;
            for (let i = 0; i < node.length; i++) {
              range.setStart(node, i);
              range.setEnd(node, i + 1);
              result.push(range.getBoundingClientRect().left);
            }
          }
          return result;
        };
        const original = bounds();
        const markup = p.innerHTML;
        window.alignmentTest.refreshTextLayout(p);
        if (markup !== p.innerHTML) throw new Error("可変幅の句読点で再計測が累積しました");
        for (const fragment of p.querySelectorAll("[data-align-fragment]")) fragment.replaceWith(...fragment.childNodes);
        for (const mark of p.querySelectorAll<HTMLElement>("[data-hang-mark]")) mark.style.letterSpacing = "";
        for (const spacer of p.querySelectorAll<HTMLElement>("[data-hang]")) spacer.style.display = "none";
        bounds().forEach((x, i) => {
          if (Math.abs(x - original[i]!) > 0.05)
            throw new Error(
              `${p.closest(".cx-element")?.getAttribute("data-element-id")}: 通常の文字列と位置が異なります: ${i} / ${x - original[i]!}px`,
            );
        });
      }
    });
    console.log("メイリオ・Meiryo UI: 4揃え × 字間2条件で、句読点前後の文字位置と再計測が合格");
    await page.evaluate((deck) => window.ptica.renderDeck(deck, {}, 1280), fontDeck);
    await page.evaluate(() => {
      for (const p of document.querySelectorAll<HTMLElement>(".cx-p")) {
        const before = p.outerHTML;
        window.alignmentTest.refreshTextLayout(p);
        if (p.outerHTML !== before)
          throw new Error(`${p.closest(".cx-element")?.getAttribute("data-element-id")}: フォント比較デッキの再計測が累積しました`);
      }
    });
    console.log("メイリオ・Meiryo UI: 折り返し・両端揃えを含む全30枚の再計測が合格");
    const references = [{ name: "center-punctuation-desktop.json", policy: referencePolicy("desktop") }];
    if (values["web-reference"]) references.push({ name: "center-punctuation.json", policy: referencePolicy("web") });
    const fixtures = references.map(({ name, policy }) => ({
      name,
      policy,
      ...(JSON.parse(readFileSync(new URL(`./fixtures/${name}`, import.meta.url), "utf8")) as {
        width: number;
        pptxSha256: string;
        reference: PdfTextItem[];
      }),
    }));
    for (const fixture of fixtures) {
      assert.equal(hash((await exportPptx(fidelity)).data), fixture.pptxSha256, `${fixture.name}: 参照のPPTXとテスト入力が変わっています`);
      assert.equal(fixture.width, 1280, `${fixture.name}: 参照の表示幅が変わっています`);
    }
    const fonts = fontEnvironment(fidelity, fileURLToPath(new URL("./fonts.conf", import.meta.url)));
    assert.ok(
      fonts.every((f) => f.family?.split(",").includes(f.requested)),
      "PowerPoint参照と同じフォントが必要です",
    );
    const metrics = fileFontMetrics(fidelity, fileURLToPath(new URL("./fonts.conf", import.meta.url)));
    const layout = await page.evaluate(([deck, metrics]) => window.ptica.renderDeck(deck, {}, 1280, metrics), [fidelity, metrics] as const);
    assert.deepEqual(
      layout[4]!.find((b) => b.elementId === "bullets-b1")!.paragraphs[1]!.map((l) => l.text),
      ["二つ目の項目。少し", "長めにして折り返す。"],
      "番号付き箇条書きの幅境界の折り返し",
    );
    const pdf = await page.pdf({ width: "1280px", height: "720px", printBackground: true });
    const pages = await page.evaluate((data) => window.ptica.renderPdf(data, 1280), [...pdf]);
    for (const fixture of fixtures) {
      let passed = 0;
      for (const item of fixture.reference) {
        for (const edge of ["start", "end"] as const) {
          const result = compareAnchor(
            pages[4]!.items,
            fixture.reference,
            { slideId: "bullets", elementId: "bullets-b2", text: item.text, edge },
            1,
          );
          if (fixture.policy.required) assert.ok(result.passed, `${fixture.name}: ${item.text} ${edge}: ${JSON.stringify(result)}`);
          if (result.passed) passed++;
          else console.log(`${fixture.policy.label}: ${item.text} ${edge}: ${JSON.stringify(result)}`);
        }
      }
      console.log(`${fixture.policy.label}: ${fixture.reference.length}行の始点・終点 ${passed}/${fixture.reference.length * 2} が1px以内`);
    }
  }
});
