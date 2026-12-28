import { copyFileSync, mkdirSync, readFileSync, rmSync, statSync, writeFileSync } from "node:fs";
import { basename, resolve } from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import { parseArgs } from "node:util";
import type { Deck } from "@ptica/extension-office/model";
import type { MeasuredTextBox } from "@ptica/renderer/engine";
import type { Page } from "playwright";
import { PNG } from "pngjs";
import { exportPptx } from "../fixtures/office-sdk.ts";
import type { TextAnchor } from "./anchors.ts";
import { preparePage } from "./browser.ts";
import {
  assertSameSize,
  assessSlide,
  compareBoxes,
  compareChartText,
  comparePixels,
  DEFAULT_LIMITS,
  type Limits,
  type PdfTextItem,
  parseLimits,
  SELF_TEST_LIMITS,
  type SlideReport,
  summarizeBoxes,
} from "./compare.ts";
import { findMissingContent } from "./content.ts";
import { assertRequiredFonts, fileFontMetrics, fontEnvironment, fontEvidence, hash } from "./environment.ts";
import {
  boundFor,
  checkKnownDifferences,
  type Judgement,
  judgeDifferences,
  type KnownDifference,
  knownDifferenceRecord,
  placeOf,
  type RecordedDifference,
  slideDifferences,
} from "./known-differences.ts";
import { exportPowerPoint, type PowerPointReference, readPowerPointReference } from "./powerpoint.ts";
import {
  applicableRecords,
  checkReferenceFormat,
  comparisonExitCode,
  type ReferencePolicy,
  referencePolicy,
  verdictPasses,
  visualVerdict,
} from "./reference-policy.ts";
import { compareRegions, slideRegions } from "./regions.ts";
export async function runVisual(args: string[], page?: Page): Promise<number> {
  let exitCode = 0;
  // Web での描画と PowerPoint の描画を比べる。画素は PowerPoint の直接PNG、文字位置は PDF のベクター座標で測る。
  // PDF しかない参照（Web版など）は、PDF を pdf.js で画像化して画素も比べる。
  //
  // usage:
  //   node tests/visual/run.ts pptx      <deck.ts> <out.pptx>              # PowerPointで開く用のPPTXを出力
  //   node tests/visual/run.ts render    <deck.ts> <outDir>                # Web で描いた PNG と行の位置を出力
  //   node tests/visual/run.ts powerpoint <deck.ts> <outDir>               # PowerPoint（COM）で参照を出力して比べる
  //   node tests/visual/run.ts compare   <deck.ts> <desktopExportDirectory> <outDir>
  //   node tests/visual/run.ts compare   <deck.ts> <reference.pdf> <outDir> --reference pdf
  //   node tests/visual/run.ts self-test <deck.ts> <outDir>                # 自分の描画を PDF にして比べる（仕組みの確認）
  //
  // <deck.ts> は `deck`（Deck）と `images`（アセットIDからバイト列）を export するモジュール。

  const WIDTH = 1280;
  const REPORT_FORMAT = 7;
  const here = fileURLToPath(new URL(".", import.meta.url));

  interface DeckModule {
    deck: Deck;
    images: Record<string, Uint8Array>;
    originalPptx?: { path: string; sha256: string };
    caseIds?: string[];
    anchors?: TextAnchor[];
    /** Differences from desktop PowerPoint that are accepted for now. */
    knownDifferences?: KnownDifference[];
    requiredFonts?: string[];
  }

  async function loadDeck(path: string): Promise<DeckModule> {
    const mod = (await import(pathToFileURL(resolve(path)).href)) as DeckModule;
    for (const anchor of mod.anchors ?? [])
      if (!mod.deck.slides.some((s) => s.id === anchor.slideId)) throw new Error(`文字境界の対象スライドがありません: ${anchor.slideId}`);
    checkKnownDifferences(mod.deck, mod.knownDifferences ?? []);
    return mod;
  }

  // ---------------------------------------------------------------------------
  // ブラウザ

  function dataUrl(mime: string, bytes: Uint8Array): string {
    return `data:${mime};base64,${Buffer.from(bytes).toString("base64")}`;
  }

  async function renderLayout(page: Page, mod: DeckModule): Promise<MeasuredTextBox[][]> {
    const urls = Object.fromEntries(
      mod.deck.assets.filter((a) => mod.images[a.id]).map((a) => [a.id, dataUrl(a.mimeType, mod.images[a.id]!)]),
    );
    // PowerPoint と比べるので、Windows のブラウザと同じフォントの寸法（usWin）で描く。
    const metrics = fileFontMetrics(mod.deck, resolve(here, "fonts.conf"));
    return page.evaluate(([deck, urls, width, metrics]) => window.ptica.renderDeck(deck, urls, width, metrics), [
      mod.deck,
      urls,
      WIDTH,
      metrics,
    ] as const);
  }

  async function renderOurs(page: Page, mod: DeckModule, outDir: string): Promise<{ pngs: string[]; layout: MeasuredTextBox[][] }> {
    const layout = await renderLayout(page, mod);
    const pngs: string[] = [];
    const slides = page.locator(".cx-slide");
    for (let i = 0; i < (await slides.count()); i++) {
      const file = resolve(outDir, `ours-${i + 1}.png`);
      await slides.nth(i).screenshot({ path: file });
      pngs.push(file);
    }
    writeFileSync(resolve(outDir, "layout.json"), JSON.stringify(layout, null, 2));
    return { pngs, layout };
  }

  async function renderReference(
    page: Page,
    pdf: Uint8Array,
    outDir: string,
    prefix = "reference",
  ): Promise<{ pngs: string[]; items: PdfTextItem[][] }> {
    const pages = await page.evaluate(({ data, width }) => window.ptica.renderPdf(data, width), {
      data: Buffer.from(pdf).toString("base64"),
      width: WIDTH,
    });
    const pngs = pages.map((p, i) => {
      const file = resolve(outDir, `${prefix}-${i + 1}.png`);
      writeFileSync(file, Buffer.from(p.png.split(",")[1]!, "base64"));
      return file;
    });
    const items = pages.map((p) => p.items);
    writeFileSync(resolve(outDir, `${prefix}-items.json`), JSON.stringify(items, null, 2));
    return { pngs, items };
  }

  // ---------------------------------------------------------------------------
  // 比較

  interface Reference {
    pdf: Uint8Array;
    /** PowerPointの直接PNG。ないときはPDFを画像化して画素を比べる。 */
    pngs?: string[];
    powerpoint?: string;
  }

  async function powerPointReference(mod: DeckModule, reference: PowerPointReference): Promise<Reference> {
    // 別の資料・別の版の出力と比べないよう、同じPPTXから出力したことを確かめる。
    const pptx = mod.originalPptx?.sha256 ?? hash((await exportPptx(mod.deck, { resolveAsset: (a) => mod.images[a.id]! })).data);
    if (reference.pptxSha256 !== pptx) throw new Error("PowerPointの出力と比較するPPTXが異なります。出力し直してください");
    const expected = [WIDTH, Math.round((WIDTH * mod.deck.slideSize.cy) / mod.deck.slideSize.cx)];
    assertSameSize([reference.width, reference.height], expected, "PowerPointのPNGの寸法");
    return { pdf: readFileSync(reference.pdf), pngs: reference.pngs, powerpoint: reference.powerpoint };
  }

  async function loadReference(mod: DeckModule, path: string): Promise<Reference> {
    const directory = statSync(path).isDirectory();
    checkReferenceFormat(policy, directory);
    return directory ? await powerPointReference(mod, readPowerPointReference(resolve(path))) : { pdf: readFileSync(path) };
  }

  function pixelDiff(a: string, b: string, out: string) {
    const pa = PNG.sync.read(readFileSync(a));
    const pb = PNG.sync.read(readFileSync(b));
    const { ratio, rawRatio, diff } = comparePixels(pa, pb, 1);
    writeFileSync(out, PNG.sync.write(diff));
    return { ratio, rawRatio };
  }

  const firstOf = (values: string[], limit: number) =>
    values.slice(0, limit).join("、") + (values.length > limit ? ` ほか${values.length - limit}件` : "");

  function describeLosses({ chartTexts, missingContent }: SlideReport, labelLimit: number): string[] {
    const chartLabels = chartTexts.flatMap(({ elementId, missingFromWeb, missingFromReference }) => [
      { side: "Web", elementId, labels: missingFromWeb.map((label) => `「${label}」`) },
      { side: "参照", elementId, labels: missingFromReference.map((label) => `「${label}」`) },
    ]);
    return [
      ...chartLabels
        .filter(({ labels }) => labels.length)
        .map(({ side, elementId, labels }) => `${side}にないグラフの文字 ${elementId}: ${firstOf(labels, labelLimit)}`),
      ...missingContent.map(
        (m) => `${m.missingFrom === "web" ? "Web" : "参照"}にない描画 (${m.x}, ${m.y}) ${m.width}×${m.height}px・${m.pixels}画素`,
      ),
    ];
  }
  const summarizeLosses = (slide: SlideReport) => firstOf(describeLosses(slide, 5), 3);

  function describeJudgement({ unexpected, worse, resolved, accepted }: Judgement) {
    const recorded =
      (label: string) =>
      ({ observed, record }: RecordedDifference) => ({
        slideId: observed.slideId,
        text: `${label} ${placeOf(observed)}: ${boundFor(observed)}（上限 ${record.atMost}・理由: ${record.reason}）`,
      });
    return {
      failures: [
        ...unexpected.map((d) => ({ slideId: d.slideId, text: `想定外の差 ${placeOf(d)}: ${boundFor(d)}` })),
        ...worse.map(recorded("悪化した差")),
        ...resolved.map((r) => ({ slideId: r.slideId, text: `解消した差 ${placeOf(r)}（記録を削除してください・理由: ${r.reason}）` })),
      ],
      accepted: accepted.map(recorded("既知の差")),
    };
  }

  function writeReport(
    outDir: string,
    mod: DeckModule,
    slides: SlideReport[],
    metadata: Record<string, unknown>,
    limits: Limits,
    missingFonts: string[],
  ): boolean {
    const deck = mod.deck;
    const judgement = judgeDifferences(
      slides.flatMap((s) => slideDifferences(s, limits)),
      applicableRecords(policy, mod.knownDifferences ?? []),
    );
    const { failures, accepted } = describeJudgement(judgement);
    const esc = (s: string) => s.replace(/[&<>]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;" })[c]!);
    const rows = slides
      .map((s) => {
        const boxes = s.boxes
          .map(
            (b) =>
              `<tr class="${b.passed ? "ok" : "ng"}"><td>${esc(b.elementId)}</td><td>${b.passed ? "合格" : "不合格"}</td>` +
              `<td>${b.empty ? "文字なし" : b.breaksMatch ? "一致" : "不一致"}</td><td>${b.pitchMax === null ? "-" : b.pitchMax.toFixed(2)}</td>` +
              `<td>${b.widthAbsMean === null ? "-" : b.widthAbsMean.toFixed(2)}</td>` +
              `<td>${b.widthMax === null ? "-" : b.widthMax.toFixed(2)}</td>` +
              `<td>${b.xMax === null ? "-" : b.xMax.toFixed(2)}</td><td>${b.yMax === null ? "-" : b.yMax.toFixed(2)}</td>` +
              `<td>${esc(b.issues.map((issue) => issue.message).join(" / "))}<br>観測差: ${esc(b.differences.join(", "))}<br>計測制約: ${esc(b.measurementIssues.join(", "))}<details><summary>行・文字境界の座標と差</summary><pre>${esc(JSON.stringify({ lines: b.lines, anchors: b.anchors }, null, 2))}</pre></details></td>` +
              `<td><pre>${esc(b.ours.join("\n"))}</pre></td><td><pre>${esc(b.reference.join("\n"))}</pre></td></tr>`,
          )
          .join("");
        const regions = s.regions
          .map(
            (r) =>
              `<tr><td>${esc(r.elementId)}</td><td>${r.ratio === null ? "未計測" : `${(r.ratio * 100).toFixed(2)}%`}</td><td>${r.rawRatio === null ? "未計測" : `${(r.rawRatio * 100).toFixed(2)}%`}</td><td>${r.passed ? "合格" : esc(r.issue ?? "不合格")}</td></tr>`,
          )
          .join("");
        const losses = describeLosses(s, Number.POSITIVE_INFINITY)
          .map((loss) => `<li>${esc(loss)}</li>`)
          .join("");
        const listed = (kind: string, lines: typeof accepted) =>
          lines
            .filter(({ slideId }) => slideId === s.slideId)
            .map(({ text }) => `<li class="${kind}">${esc(text)}</li>`)
            .join("");
        const judged = listed("failure", failures) + listed("accepted", accepted);
        return (
          `<h2>${s.index}. ${esc(s.slideId)}（${s.passed ? "合格" : "不合格"}・判定用画素差 ${(s.diffRatio * 100).toFixed(2)}%、生の画素差 ${(s.rawRatio * 100).toFixed(2)}%）</h2><p>内容: ${s.checks.content ? "合格" : "不合格"} / レイアウト: ${s.checks.layout ? "合格" : "不合格"} / 見た目: ${s.checks.appearance ? "合格" : "不合格"}</p><p>${esc(s.issues.join(" / "))}</p>${losses ? `<details class="losses"><summary>${esc(summarizeLosses(s))}</summary><ul>${losses}</ul></details>` : ""}${judged ? `<ul>${judged}</ul>` : ""}` +
          `<div class="imgs"><figure><img src="ours-${s.index}.png"><figcaption>Web</figcaption></figure>` +
          `<figure><img src="reference-${s.index}.png"><figcaption>${esc(String(metadata.referenceImage))}</figcaption></figure>` +
          `<figure><img src="diff-${s.index}.png"><figcaption>差分</figcaption></figure></div>` +
          `<table><tr><th>要素</th><th>判定</th><th>文字列・折り返し</th><th>行間最大差(px)</th><th>行幅平均絶対差(px)</th><th>行幅最大差(px)</th><th>x最大差(px)</th><th>y最大差(px)</th><th>理由</th><th>Web の行</th><th>参照の行</th></tr>${boxes}</table><details><summary>要素領域の画像比較</summary><p>固定した領域の比較です。重なった要素は分離しません。枠外の描画は全体の画像差で補います。</p><table><tr><th>要素</th><th>判定用画素差</th><th>生の画素差</th><th>判定</th></tr>${regions}</table></details>`
        );
      })
      .join("");
    const checks = {
      content: slides.every((s) => s.checks.content),
      layout: slides.every((s) => s.checks.layout),
      appearance: slides.every((s) => s.checks.appearance),
    };
    const all = slides.flatMap((s) => s.boxes);
    const visualMatch = slides.length > 0 && slides.every((s) => s.passed);
    const verdict = visualVerdict(policy, visualMatch, missingFonts, judgement);
    const passed = verdictPasses(verdict);
    const cases = mod.caseIds ? all.filter((b) => mod.caseIds!.includes(b.elementId)) : all;
    const points = all.flatMap((b) => b.anchors);
    const metrics = {
      all: summarizeBoxes(all, limits),
      cases: summarizeBoxes(cases, limits),
      anchors: { total: points.length, measured: points.filter((p) => p.measured).length, passed: points.filter((p) => p.passed).length },
    };
    const details = `検証対象の項目別合格：${(
      [
        ["位置", metrics.cases.position],
        ["幅", metrics.cases.width],
        ["行間", metrics.cases.pitch],
      ] as const
    )
      .map(([label, m]) => `${label} ${m.passed}/${m.measured}`)
      .join(
        "、",
      )}（分母は計測できたボックス数）。全体画素差の合格 ${slides.filter((s) => s.diffRatio <= limits.pixelRatio).length}/${slides.length} 枚。要素領域の合格 ${slides.flatMap((s) => s.regions).filter((r) => r.passed).length}/${slides.flatMap((s) => s.regions).length} 個。`;
    const summary = `${policy.label} ${verdict === "font-substitution" ? `unverified (font substitution: ${missingFonts.join(", ")})` : verdict === "known-differences" ? `合格（既知の差 ${accepted.length} 件）` : passed ? "合格" : "不合格"}：テキストボックス ${all.length} 個中、折り返し一致 ${metrics.all.breaksMatched} 個、文字なし ${metrics.all.empty} 個。検証対象 ${cases.length} 個中、合格 ${cases.filter((b) => b.passed).length} 個。文字境界 ${metrics.anchors.passed}/${metrics.anchors.total} 個合格（未計測 ${metrics.anchors.total - metrics.anchors.measured} 個）`;

    writeFileSync(
      resolve(outDir, "report.html"),
      `<!doctype html><meta charset="utf-8"><title>Ptica visual report</title><style>
body{font-family:sans-serif;margin:16px}.imgs{display:flex;gap:8px}figure{margin:0}img{width:420px;border:1px solid #ccc}
table{border-collapse:collapse;margin:8px 0 32px}td,th{border:1px solid #ccc;padding:4px;vertical-align:top;font-size:12px}
pre{margin:0;white-space:pre-wrap}tr.ng td:nth-child(2){color:#c00;font-weight:bold}.losses,.failure{color:#c00}.accepted{color:#666}</style>
<h1>${esc(`${deck.slides.length} 枚`)} / ${esc(summary)}</h1><p>${esc(details)}</p><p>文字列が対応しない行は位置・幅・行間を未計測にします。画像は1px近傍の色とインク量を双方向で照合し、輪郭のラスタライズ差を分離します。生の画素差も併記します。片方にしかない描画やグラフの文字は、画素差の割合によらず内容の不合格にします。</p><p>許容値: ${esc(JSON.stringify(limits))}</p>${rows}`,
    );
    writeFileSync(
      resolve(outDir, "report.json"),
      JSON.stringify(
        {
          formatVersion: REPORT_FORMAT,
          kind: { desktop: "desktop-slide-rendering", pdf: "pdf-print-layout", web: "web-print-layout", pipeline: "pipeline-self-test" }[
            policy.kind
          ],
          metadata,
          reference: policy,
          limits,
          passed,
          verdict,
          visualMatch,
          missingFonts,
          judgement,
          checks,
          summary,
          metrics,
          slides,
        },
        null,
        2,
      ),
    );
    console.log(summary);
    console.log(details);
    console.log(
      `内容: ${checks.content ? "合格" : "不合格"} / レイアウト: ${checks.layout ? "合格" : "不合格"} / 見た目: ${checks.appearance ? "合格" : "不合格"}`,
    );
    for (const s of slides) {
      console.log(`  slide ${s.index} ${s.slideId}: ${s.passed ? "合格" : "不合格"}・画素の差 ${(s.diffRatio * 100).toFixed(2)}%`);
      if (!s.checks.content) console.log(`    ${summarizeLosses(s)}`);
    }
    for (const { text } of failures) console.log(text);
    if (accepted.length) console.log(`受け入れた既知の差: ${accepted.length} 件`);
    const unrecorded = [...judgement.unexpected, ...judgement.worse.map(({ observed }) => observed)];
    if (policy.kind === "desktop" && unrecorded.length) {
      console.log("差を受け入れる場合は、理由を書いて knownDifferences に記録してください:");
      for (const difference of unrecorded) console.log(`  ${knownDifferenceRecord(difference)},`);
    }
    return passed;
  }

  async function printPdf(page: Page, deck: Deck): Promise<Uint8Array> {
    return page.pdf({ width: `${WIDTH}px`, height: `${(WIDTH * deck.slideSize.cy) / deck.slideSize.cx}px`, printBackground: true });
  }

  async function compare(
    mod: DeckModule,
    load: () => Reference | Promise<Reference>,
    outDir: string,
    page: Page,
    limits: Limits,
  ): Promise<void> {
    let reference: Reference | undefined;
    try {
      // 参照の出力・照合の失敗も比較の失敗として報告する。
      reference = await load();
      await compareDeck(mod, reference, outDir, page, limits);
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      // 前回の成功レポートが残り、今回も成功したように見えることを防ぐ。
      writeFileSync(
        resolve(outDir, "report.json"),
        JSON.stringify(
          {
            formatVersion: REPORT_FORMAT,
            passed: false,
            reference: policy,
            limits,
            issues: [message],
            referenceSha256: reference ? hash(reference.pdf) : null,
          },
          null,
          2,
        ),
      );
      writeFileSync(
        resolve(outDir, "report.html"),
        '<!doctype html><meta charset="utf-8"><p>比較を完了できませんでした。report.json の理由を確認してください。</p>',
      );
      throw error;
    }
  }

  async function compareDeck(mod: DeckModule, reference: Reference, outDir: string, page: Page, limits: Limits): Promise<void> {
    const { pdf } = reference;
    const ours = await renderOurs(page, mod, outDir);
    // 両側を PDF のベースライン座標で測り、DOM の文字矩形との差を行間誤差に混ぜない。
    const webPdf = await printPdf(page, mod.deck);
    writeFileSync(resolve(outDir, "web.pdf"), webPdf);
    const web = await renderReference(page, webPdf, outDir, "web-pdf");
    const ref = await renderReference(page, pdf, outDir, reference.pngs ? "reference-pdf" : "reference");
    // PowerPointの直接PNGは、PDFをpdf.jsで画像化した場合と字形の太さ・アンチエイリアスが異なる。画素はPowerPointの描画と比べる。
    const referencePngs =
      reference.pngs?.map((source, i) => {
        const file = resolve(outDir, `reference-${i + 1}.png`);
        copyFileSync(source, file);
        return file;
      }) ?? ref.pngs;
    assertSameSize([ours.pngs.length], [web.pngs.length], "Web PDF のページ数");
    assertSameSize([ours.pngs.length], [ref.pngs.length], "参照 PDF のページ数");
    assertSameSize([ours.pngs.length], [referencePngs.length], "参照 PNG の枚数");
    const slides: SlideReport[] = [];
    for (let i = 0; i < ours.pngs.length; i++) {
      const { ratio: diffRatio, rawRatio } = pixelDiff(ours.pngs[i]!, referencePngs[i]!, resolve(outDir, `diff-${i + 1}.png`));
      const { boxes, issues } = compareBoxes(
        mod.deck,
        i,
        ours.layout[i]!,
        web.items[i]!,
        ref.items[i]!,
        WIDTH,
        limits,
        mod.anchors?.filter((a) => a.slideId === mod.deck.slides[i]!.id),
      );
      // self-testも画面とpdf.jsの異なる描画経路を比べる。全体・要素領域を同じ方式で検査する。
      const oursPng = PNG.sync.read(readFileSync(ours.pngs[i]!));
      const refPng = PNG.sync.read(readFileSync(referencePngs[i]!));
      // 要素領域は文書の座標を表示幅 WIDTH で写す。画像の縮尺が違うと、両方の画像の同じ間違った場所を比べて
      // 差を見逃す（比較の結果には現れない）ため、画像が領域と同じ縮尺であることを先に確かめる。
      const expected = [WIDTH, Math.round((WIDTH * mod.deck.slideSize.cy) / mod.deck.slideSize.cx)];
      assertSameSize([oursPng.width, oursPng.height], expected, "自分の描画の画像サイズと要素領域の縮尺");
      assertSameSize([refPng.width, refPng.height], expected, "参照の画像サイズと要素領域の縮尺");
      const regions = compareRegions(oursPng, refPng, slideRegions(mod.deck, i, WIDTH), limits.regionPixelRatio, 1);
      const measured = {
        boxes,
        issues,
        diffRatio,
        regions,
        missingContent: findMissingContent(oursPng, refPng),
        chartTexts: compareChartText(mod.deck, i, web.items[i]!, ref.items[i]!, WIDTH),
      };
      const checks = assessSlide(measured, limits);
      slides.push({ index: i + 1, slideId: mod.deck.slides[i]!.id, ...measured, rawRatio, checks, passed: checks.passed });
    }
    const fonts = fontEnvironment(mod.deck, resolve(here, "fonts.conf"));
    const missingFonts = fontEvidence(mod.deck, fonts)
      .filter((f) => f.active && !f.available)
      .map((f) => f.requested);
    const metadata = {
      referenceKind: policy.label,
      referenceImage: reference.pngs ? "PowerPointの直接PNG" : "参照PDFをpdf.jsで画像化",
      powerpoint: reference.powerpoint,
      referencePngSha256: reference.pngs?.map((file) => hash(readFileSync(file))),
      imageComparison: {
        distancePx: 1,
        colorThreshold: 0.1,
        bidirectional: true,
        coverageKernel: [1, 2, 1],
      },
      referenceSha256: hash(pdf),
      webPdfSha256: hash(webPdf),
      deckSha256: hash(JSON.stringify(mod.deck)),
      pptxOrigin: mod.originalPptx ? "import-source" : "ptica-export",
      pptxSha256: mod.originalPptx?.sha256 ?? hash((await exportPptx(mod.deck, { resolveAsset: (a) => mod.images[a.id]! })).data),
      node: process.version,
      platform: process.platform,
      chromium: page.context().browser()?.version(),
      pdfjs: JSON.parse(readFileSync(fileURLToPath(import.meta.resolve("pdfjs-dist/package.json")), "utf8")).version,
      fontconfigSha256: hash(readFileSync(resolve(here, "fonts.conf"))),
      fonts,
      width: WIDTH,
      deviceScaleFactor: 1,
    };
    exitCode = comparisonExitCode(writeReport(outDir, mod, slides, metadata, limits, missingFonts), policy);
  }

  // ---------------------------------------------------------------------------

  const { values, positionals } = parseArgs({
    args,
    options: { limits: { type: "string" }, reference: { type: "string" } },
    allowPositionals: true,
  });
  const [command, deckPath, ...rest] = positionals;
  if (values.reference && command !== "compare") throw new Error("--reference は compare でのみ指定できます");
  const policy: ReferencePolicy =
    command === "self-test" ? { kind: "pipeline", label: "画面/PDF経路の検証", required: true } : referencePolicy(values.reference);
  const defaults = command === "self-test" ? SELF_TEST_LIMITS : DEFAULT_LIMITS;
  const limits = values.limits ? parseLimits(JSON.parse(readFileSync(values.limits, "utf8")), defaults) : defaults;
  if (!command || !deckPath || !["pptx", "render", "powerpoint", "compare", "self-test"].includes(command)) {
    console.error(
      "使い方: run.ts <pptx|render|powerpoint|compare|self-test> <deck.ts> ... [--limits 許容値.json] [--reference desktop|pdf|web]",
    );
    return 2;
  }
  const mod = await loadDeck(deckPath);
  if (command !== "pptx" && mod.requiredFonts?.length) {
    assertRequiredFonts(fontEnvironment(mod.deck, resolve(here, "fonts.conf")), mod.requiredFonts);
  }

  if (command === "pptx") {
    const out = rest[0] ?? `out/${basename(deckPath, ".ts")}.pptx`;
    const { data, diagnostics } = await exportPptx(mod.deck, { resolveAsset: (a) => mod.images[a.id]! });
    for (const d of diagnostics) console.warn(`${d.severity}: ${d.code} ${d.message}`);
    mkdirSync(resolve(out, ".."), { recursive: true });
    writeFileSync(out, data);
    console.log(`wrote ${out}`);
  } else {
    const outDir = resolve(command === "compare" ? (rest[1] ?? "out/visual") : (rest[0] ?? "out/visual"));
    mkdirSync(outDir, { recursive: true });
    if (!page) throw new Error("描画用ページがありません");
    await preparePage(page);
    if (command === "render") {
      const { pngs } = await renderOurs(page, mod, outDir);
      console.log(`wrote ${pngs.length} slides to ${outDir}`);
    } else if (command === "compare") {
      await compare(mod, () => loadReference(mod, rest[0]!), outDir, page, limits);
    } else if (command === "powerpoint") {
      const pptx = mod.originalPptx?.path ?? resolve(outDir, "deck.pptx");
      if (mod.originalPptx) {
        if (hash(readFileSync(pptx)) !== mod.originalPptx.sha256) throw new Error("The original PPTX changed after import.");
      } else {
        const { data, diagnostics } = await exportPptx(mod.deck, { resolveAsset: (a) => mod.images[a.id]! });
        for (const d of diagnostics) console.warn(`${d.severity}: ${d.code} ${d.message}`);
        writeFileSync(pptx, data);
      }
      // 前回の出力と混ざらないよう、PowerPointの出力先は毎回作り直す。
      const directory = resolve(outDir, "powerpoint");
      rmSync(directory, { recursive: true, force: true });
      await compare(mod, () => powerPointReference(mod, exportPowerPoint(pptx, directory, WIDTH)), outDir, page, limits);
    } else if (command === "self-test") {
      // 自分の描画を Chromium で PDF にし、それを参照として比べる。比較の仕組み自体の確認用。
      await renderOurs(page, mod, outDir);
      const pdf = await printPdf(page, mod.deck);
      await compare(mod, () => ({ pdf }), outDir, page, limits);
    } else {
      throw new Error(`unknown command: ${command}`);
    }
    console.log(`report: ${resolve(outDir, "report.html")}`);
  }

  return exitCode;
}
