import assert from "node:assert/strict";
import { PNG } from "pngjs";
import {
  createEmptyDeck,
  createFrame,
  createImage,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
} from "../../packages/extension-office/src/model.ts";
import { test } from "../playwright/fixtures.ts";
import { preparePage } from "./browser.ts";
import { assertPrintedPages } from "./print-assertions.ts";

test("pdf-print-check", async ({ page }) => {
  const deck = createEmptyDeck();
  deck.slideSize = { cx: 12800000, cy: 7200000 };
  deck.theme.fonts = { major: { latin: "sans-serif", eastAsian: "sans-serif" }, minor: { latin: "sans-serif", eastAsian: "sans-serif" } };
  const box = (id: string, y: number, height: number, text: string) =>
    createTextBox(id, createFrame(0, y, 12800000, height), {
      ...createTextBody([createParagraph([createTextRun(text, { size: 1400 })], { lineSpacing: { kind: "percent", value: 125000 } })]),
      anchor: "middle",
      insets: { top: 251969, bottom: 251969, left: 100000, right: 100000 },
    });
  // 公開資料と同じく、枠の下端はスライド外、文字自体はページ内。後続ページがあると印刷で文字が消えていた。
  deck.slides = [
    createSlide("first", [box("footer", 6483730, 724409, "Footer on first page")]),
    createSlide("second", [box("heading", 500000, 1000000, "Second page")]),
  ];
  await preparePage(page);
  await page.evaluate((d) => window.ptica.renderDeck(d, {}, 1280), deck);
  const pdf = await page.pdf({ width: "1280px", height: "720px", printBackground: true });
  const encoded = await page.evaluate((data) => window.ptica.renderPdf(data, 1280), pdf.toString("base64"));
  assert.equal(encoded.length, 2, "余計な空白ページを作らない");
  assert.equal(encoded[0]!.items.map((i) => i.text).join(""), "Footer on first page", "1枚目の文字を欠落させない");
  assert.equal(encoded[1]!.items.map((i) => i.text).join(""), "Second page", "次ページの文字を混ぜない");
  const bytes = await page.evaluate((data) => window.ptica.renderPdf(data, 1280), [...pdf]);
  assert.deepEqual(encoded, bytes, "転送方法で画素や文字の座標を変えない");
});

test("pdf-print-check: 段落端余白と上下揃えで本文・折り返しを保持する", async ({ page }) => {
  const deck = createEmptyDeck();
  deck.slideSize = { cx: 9144000, cy: 5143500 };
  deck.theme.fonts = { major: { latin: "sans-serif", eastAsian: "sans-serif" }, minor: { latin: "sans-serif", eastAsian: "sans-serif" } };
  for (const anchor of ["top", "middle", "bottom"] as const)
    for (const edges of [false, true]) {
      const body = createTextBody(
        ["First paragraph wraps across lines in this box.", "Second paragraph."].map((t) =>
          createParagraph([createTextRun(t, { size: 1800 })], {
            spaceBefore: { kind: "points", value: 1000 },
            spaceAfter: { kind: "points", value: 600 },
          }),
        ),
        { anchor, paragraphSpacingAtEdges: edges, insets: { top: 0, bottom: 0, left: 0, right: 0 } },
      );
      deck.slides.push(
        createSlide(`${anchor}-${edges}`, [createTextBox(`box-${anchor}-${edges}`, createFrame(500000, 500000, 3000000, 4000000), body)]),
      );
    }
  await preparePage(page);
  await page.evaluate((d) => window.ptica.renderDeck(d, {}, 1280), deck);
  const rects = await page.evaluate(() =>
    [...document.querySelectorAll(".cx-slide")].map((slide) => {
      const origin = slide.getBoundingClientRect();
      return [...slide.querySelectorAll(".cx-p")].map((p) => {
        const range = document.createRange();
        range.selectNodeContents(p.querySelector(".cx-lines")!);
        return [...range.getClientRects()]
          .filter((r) => r.width > 0)
          .map((r) => ({ y: r.y - origin.y, x: r.x - origin.x, width: r.width }));
      });
    }),
  );
  const unit = 1280 / 720;
  for (const [i, delta] of [10 * unit, 2 * unit, -6 * unit].entries()) {
    const a = rects[i * 2]!.flat(),
      b = rects[i * 2 + 1]!.flat();
    assert.equal(a.length, b.length, "段落端余白だけで折り返しを変えない");
    for (const [j, r] of a.entries()) {
      assert.ok(Math.abs(b[j]!.y - r.y - delta) < 0.1, "上下揃えに応じた余白の位置");
      assert.equal(b[j]!.x, r.x);
      assert.equal(b[j]!.width, r.width);
    }
  }
  const pdf = await page.pdf({ width: "1280px", height: "720px", printBackground: true });
  const pages = await page.evaluate((data) => window.ptica.renderPdf(data, 1280), pdf.toString("base64"));
  assert.equal(pages.length, 6);
  for (const p of pages)
    assert.equal(
      p.items
        .map((i) => i.text)
        .join("")
        .replace(/\s/g, ""),
      "Firstparagraphwrapsacrosslinesinthisbox.Secondparagraph.",
      "印刷でも本文が欠落しない",
    );
});

test("pdf-print-check: 上付き文字が本文の行高を押し広げない", async ({ page }) => {
  const deck = createEmptyDeck();
  deck.slideSize = { cx: 9144000, cy: 5143500 };
  deck.theme.fonts = { major: { latin: "sans-serif", eastAsian: "sans-serif" }, minor: { latin: "sans-serif", eastAsian: "sans-serif" } };
  for (const baseline of [0, 30000]) {
    const body = createTextBody([
      createParagraph([
        createTextRun("Body", { size: 1600 }),
        createTextRun("1", { size: 1600, baseline }),
        createTextRun(" text", { size: 1600 }),
      ]),
      createParagraph([createTextRun("Next paragraph", { size: 1600 })]),
    ]);
    deck.slides.push(
      createSlide(`slide-${baseline}`, [createTextBox(`box-${baseline}`, createFrame(500000, 500000, 8000000, 3000000), body)]),
    );
  }
  await preparePage(page);
  await page.evaluate((d) => window.ptica.renderDeck(d, {}, 1280), deck);
  const pdf = await page.pdf({ width: "1280px", height: "720px", printBackground: true });
  const pages = await page.evaluate((data) => window.ptica.renderPdf(data, 1280), pdf.toString("base64"));
  const normal = pages[0]!.items.find((i) => i.text.includes("Next paragraph"))!;
  const raised = pages[1]!.items.find((i) => i.text.includes("Next paragraph"))!;
  assert.ok(Math.abs(normal.y - raised.y) < 0.1, "上付き文字だけで後続段落を下げない");
  const body = pages[1]!.items.find((i) => i.text === "Body")!;
  const superscript = pages[1]!.items.find((i) => i.text === "1")!;
  assert.ok(Math.abs(superscript.height / body.height - 2 / 3) < 0.002, "印刷の上付き字形も元サイズの2/3");
  assert.ok(Math.abs(body.y - superscript.y - body.height * 0.3) < 0.1, "上げ幅は元の文字サイズを基準にする");
});

test("pdf-print-check: 行末空白で見えない行を増やさず、空段落と明示改行の行は保つ", async ({ page }) => {
  const deck = createEmptyDeck();
  deck.slideSize = { cx: 12800000, cy: 7200000 };
  deck.theme.fonts = { major: { latin: "monospace", eastAsian: "monospace" }, minor: { latin: "monospace", eastAsian: "monospace" } };
  for (const [index, suffix] of ["", " ", "   ", "\u3000"].entries()) {
    const run = createTextRun(`1234567890${suffix}`, { size: 2000 });
    const body = createTextBody(
      [
        createParagraph([run]),
        createParagraph([createTextRun("Next", { size: 2000 })]),
        createParagraph([], { endStyle: run.style }),
        createParagraph([createTextRun("Last", { size: 2000 }), { type: "break", style: run.style }]),
      ],
      { insets: { top: 0, bottom: 0, left: 0, right: 0 } },
    );
    deck.slides.push(createSlide(`slide-${index}`, [createTextBox(`box-${index}`, createFrame(500000, 500000, 8000000, 5000000), body)]));
  }
  await preparePage(page);
  await page.evaluate((d) => window.ptica.renderDeck(d, {}, 1280), deck);
  const rects = await page.evaluate(() => {
    const first = document.querySelector(".cx-run:not([data-end])")!;
    const range = document.createRange();
    range.selectNodeContents(first);
    // 本文は収まり、末尾の空白だけが枠からはみ出す幅。特定フォントの固定字幅に依存させない。
    const width = range.getBoundingClientRect().width + 0.25;
    for (const p of document.querySelectorAll<HTMLElement>(".cx-p")) p.style.width = `${width}px`;
    return [...document.querySelectorAll(".cx-slide")].map((slide) => {
      const origin = slide.getBoundingClientRect().y;
      return [...slide.querySelectorAll(".cx-p")].map((p) => ({
        y: p.getBoundingClientRect().y - origin,
        height: p.getBoundingClientRect().height,
      }));
    });
  });
  for (const r of rects) {
    assert.deepEqual(r, rects[0], "末尾空白で段落高や後続の行位置を変えない");
    assert.ok(r[2]!.height > 0, "空段落の高さを保つ");
    assert.ok(Math.abs(r[3]!.height - r[0]!.height * 2) < 0.1, "明示改行の後にも空行を保つ");
  }
});

test("pdf-print-check: 長音記号の前で本文を余分に追い出さない", async ({ page }) => {
  const deck = createEmptyDeck();
  deck.strictFirstAndLastChars = false;
  deck.theme.fonts = { major: { latin: "sans-serif", eastAsian: "sans-serif" }, minor: { latin: "sans-serif", eastAsian: "sans-serif" } };
  deck.slides = [
    createSlide("s", [
      createTextBox("t", createFrame(0, 0, 5000000, 3000000), createTextBody([createParagraph([createTextRun("全体ファシリテーター")])])),
    ]),
  ];
  await preparePage(page);
  await page.evaluate((d) => window.ptica.renderDeck(d, {}, 1280), deck);
  const lines = await page.evaluate(() => {
    const p = document.querySelector<HTMLElement>(".cx-p")!;
    const node = p.querySelector(".cx-run > span")!.firstChild!;
    const range = document.createRange();
    range.setStart(node, 0);
    range.setEnd(node, 7);
    p.style.width = `${range.getBoundingClientRect().width + 0.25}px`;
    return Array.from({ length: node.textContent!.length }, (_, i) => {
      range.setStart(node, i);
      range.setEnd(node, i + 1);
      return range.getBoundingClientRect().y;
    });
  });
  assert.equal(lines[6], lines[0], "テまで同じ行に収める");
  assert.ok(lines[7]! > lines[6]!, "次行の先頭の長音を許す");
});

test("pdf-print-check: ぶら下げインデントのタブで本文の開始位置と行高を保つ", async ({ page }) => {
  const deck = createEmptyDeck();
  deck.theme.fonts = { major: { latin: "sans-serif", eastAsian: "sans-serif" }, minor: { latin: "sans-serif", eastAsian: "sans-serif" } };
  const paragraph = (text: string) => createParagraph([createTextRun(text, { size: 800 })], { marginLeft: 300000, indent: -300000 });
  deck.slides = [
    createSlide("s", [
      createTextBox(
        "t",
        createFrame(0, 0, 7000000, 3000000),
        createTextBody([paragraph("1\tBody"), paragraph("Body")], { insets: { left: 0, right: 0, top: 0, bottom: 0 } }),
      ),
    ]),
  ];
  await preparePage(page);
  await page.evaluate((d) => window.ptica.renderDeck(d, {}, 1280), deck);
  const measured = await page.evaluate(() => {
    const ps = [...document.querySelectorAll<HTMLElement>(".cx-p")];
    const tab = ps[0]!.querySelector("[data-tab]")!;
    const range = document.createRange();
    range.selectNodeContents(tab.nextElementSibling!);
    return {
      heights: ps.map((p) => p.getBoundingClientRect().height),
      start: range.getBoundingClientRect().left - ps[0]!.getBoundingClientRect().left,
      margin: parseFloat(ps[0]!.style.paddingLeft),
    };
  });
  assert.ok(Math.abs(measured.start - measured.margin) < 0.1, "最初のタブはぶら下げの本文開始位置へ進む");
  assert.ok(Math.abs(measured.heights[0]! - measured.heights[1]!) < 0.1, "タブを入れても行高を広げない");
});

test("pdf-print-check: 本文のある行を改行文字の大きな書式で広げない", async ({ page }) => {
  const deck = createEmptyDeck();
  for (const size of [1400, 1600]) {
    const body = createTextBody([
      createParagraph([
        createTextRun("First", { size: 1400 }),
        { type: "break", style: createTextRun("", { size }).style },
        createTextRun("Footnote", { size: 800 }),
      ]),
    ]);
    deck.slides.push(createSlide(`s-${size}`, [createTextBox(`t-${size}`, createFrame(0, 0, 7000000, 3000000), body)]));
  }
  await preparePage(page);
  const rows = [];
  // 同じ原点で描き、ページ位置を加減する浮動小数点の丸めを比較に混ぜない。
  for (const slide of deck.slides) {
    await page.evaluate((d) => window.ptica.renderDeck(d, {}, 1280), { ...deck, slides: [slide] });
    rows.push(
      await page.evaluate(() =>
        [...document.querySelectorAll(".cx-run:not([data-end])")].map((r) => ({
          y: r.getBoundingClientRect().y,
          height: r.getBoundingClientRect().height,
        })),
      ),
    );
  }
  assert.deepEqual(rows[0], rows[1], "改行の書式だけで本文・次行の位置を変えない");
});

test("pdf-print-check: 欧文の単語内改行を段落ごとに切り替える", async ({ page }) => {
  const deck = createEmptyDeck();
  const paragraph = (latinLineBreak: boolean) => createParagraph([createTextRun("aa bbbbbbbb", { size: 1800 })], { latinLineBreak });
  deck.slides = [
    createSlide("s", [createTextBox("t", createFrame(0, 0, 6000000, 3000000), createTextBody([paragraph(true), paragraph(false)]))]),
  ];
  await preparePage(page);
  await page.evaluate((d) => window.ptica.renderDeck(d, {}, 1280), deck);
  const positions = await page.evaluate(() =>
    [...document.querySelectorAll<HTMLElement>(".cx-p")].map((p) => {
      const text = p.querySelector(".cx-run > span")!.firstChild!;
      const range = document.createRange();
      range.setStart(text, 0);
      range.setEnd(text, 5);
      p.style.width = `${range.getBoundingClientRect().width + 0.25}px`;
      return [0, 3, 5].map((i) => {
        range.setStart(text, i);
        range.setEnd(text, i + 1);
        return range.getBoundingClientRect().y;
      });
    }),
  );
  assert.equal(positions[0]![0], positions[0]![1], "有効なら単語の一部を前行に収める");
  assert.ok(positions[0]![2]! > positions[0]![0]!);
  assert.ok(positions[1]![1]! > positions[1]![0]!, "無効なら単語ごと次行に送る");
});

test("pdf-print-check: 画像外の余白を保ち、外側の影を画面とPDFに描く", async ({ page }) => {
  const deck = createEmptyDeck();
  deck.assets = [{ id: "image", kind: "image", mimeType: "image/png", uri: "test.png", pixelWidth: 10, pixelHeight: 10 }];
  const shadow = { color: { kind: "rgb", value: "FF0000" }, blurRadius: 0, distance: 190500, angle: 0, rotateWithShape: true } as const;
  const image = createImage("i", "image", createFrame(0, 0, 952500, 952500), {
    crop: { left: -100000, right: 0, top: 0, bottom: 0 },
    shadow,
  });
  const shape = createShape("r", "rect", createFrame(0, 1905000, 952500, 952500), {
    fill: { kind: "solid", color: { kind: "rgb", value: "000000" } },
    line: { kind: "none" },
    shadow,
  });
  deck.slides = [createSlide("s", [image, shape])];
  await preparePage(page);
  const raster = new PNG({ width: 10, height: 10 });
  for (let i = 0; i < raster.data.length; i += 4) raster.data.set([0, 255, 0, 255], i);
  await page.evaluate(([deck, url]) => window.ptica.renderDeck(deck, { image: url }, 1280), [
    deck,
    `data:image/png;base64,${PNG.sync.write(raster).toString("base64")}`,
  ] as const);
  const check = (png: PNG) => {
    const rgb = (x: number, y: number) => [...png.data.subarray((y * png.width + x) * 4, (y * png.width + x) * 4 + 3)];
    assert.deepEqual(rgb(20, 50), [255, 255, 255], "負のcropが作る余白を残す");
    assert.deepEqual(rgb(70, 50), [0, 255, 0], "元画像を可視領域に収める");
    assert.deepEqual(rgb(110, 50), [255, 0, 0], "画像の外側にも影を描く");
    assert.deepEqual(rgb(110, 250), [255, 0, 0], "図形の外側にも影を描く");
  };
  check(PNG.sync.read(await page.locator(".cx-slide").screenshot()));
  const pdf = await page.pdf({ width: "1280px", height: "720px", printBackground: true });
  const rendered = await page.evaluate((data) => window.ptica.renderPdf(data, 1280), pdf.toString("base64"));
  const first = rendered[0]!;
  check(PNG.sync.read(Buffer.from(first.png.split(",")[1]!, "base64")));
});

test("pdf-print-check: 右揃えの末尾空白で本文を左へずらさない", async ({ page }) => {
  const deck = createEmptyDeck();
  deck.slides = [
    createSlide("s", [
      createTextBox(
        "t",
        createFrame(0, 0, 4000000, 3000000),
        createTextBody(["P29-27", "P29-27 "].map((t) => createParagraph([createTextRun(t, { size: 2100 })], { align: "right" }))),
      ),
    ]),
  ];
  await preparePage(page);
  await page.evaluate((d) => window.ptica.renderDeck(d, {}, 1280), deck);
  const starts = await page.evaluate(() =>
    [...document.querySelectorAll(".cx-p")].map((p) => {
      const text = p.querySelector(".cx-run > span")!.firstChild!;
      const range = document.createRange();
      range.setStart(text, 0);
      range.setEnd(text, 1);
      return range.getBoundingClientRect().x;
    }),
  );
  assert.equal(starts[0], starts[1], "空白を文書に残したまま本文の右端をそろえる");
});

test("pdf-print-check: 欧文の途中改行を許可したURLはスラッシュの直前で折り返す", async ({ page }) => {
  const deck = createEmptyDeck();
  deck.slideSize = { cx: 9144000, cy: 5143500 };
  const text = "https://www.esri.com/ja-jp/arcgis/products/arcgis-hub/overview";
  const style = {
    size: 1100,
    kerning: 0,
    fonts: { latin: { kind: "name" as const, value: "monospace" }, eastAsian: { kind: "name" as const, value: "monospace" } },
  };
  await preparePage(page);
  // 公開導入編のURLと同じ境界を、CIにもある等幅フォントで再現する。
  const width = await page.evaluate(() => {
    const ctx = document.createElement("canvas").getContext("2d")!;
    ctx.font = `${(11 * 1280) / 720}px monospace`;
    ctx.fontKerning = "none";
    return ctx.measureText("https://www.esri.com/ja-jp/arcgis").width + ctx.measureText("/").width / 2;
  });
  deck.slides = [
    createSlide("s", [
      createTextBox("url", createFrame(0, 0, Math.round((width * deck.slideSize.cx) / 1280), 1000000), {
        ...createTextBody([
          createParagraph([createTextRun(text, style)], { latinLineBreak: true, endStyle: createTextRun("", style).style }),
        ]),
        insets: { left: 0, right: 0, top: 0, bottom: 0 },
      }),
    ]),
  ];
  await page.evaluate((d) => window.ptica.renderDeck(d, {}, 1280), deck);
  const pdf = await page.pdf({ width: "1280px", height: "720px", printBackground: true });
  const rendered = await page.evaluate((data) => window.ptica.renderPdf(data, 1280), pdf.toString("base64"));
  const lines = new Map<number, string>();
  for (const item of rendered[0]!.items) lines.set(item.y, (lines.get(item.y) ?? "") + item.text);
  assert.deepEqual([...lines.values()], ["https://www.esri.com/ja-jp/arcgis", "/products/arcgis-hub/overview"]);
  assert.equal([...lines.values()].join(""), text, "PDFでも文字を欠落させない");
});

for (const font of ["sans-serif", "serif", "monospace"]) {
  test(`pdf-print-check: 印刷用の文書を1枚1ページで、画面と同じ配置のPDFにする (${font})`, async ({ page }) => {
    const deck = createEmptyDeck();
    deck.slideSize = { cx: 12192000, cy: 6858000 };
    deck.theme.fonts = { major: { latin: font, eastAsian: font }, minor: { latin: font, eastAsian: font } };
    deck.assets = [{ id: "image", kind: "image", mimeType: "image/png", uri: "test.png", pixelWidth: 10, pixelHeight: 10 }];
    const raster = new PNG({ width: 10, height: 10 });
    for (let i = 0; i < raster.data.length; i += 4) raster.data.set([220, 20, 60, 255], i);
    const images = { image: `data:image/png;base64,${PNG.sync.write(raster).toString("base64")}` };
    const box = (id: string, y: number, text: string) =>
      createTextBox(id, createFrame(500000, y, 8000000, 800000), createTextBody([createParagraph([createTextRun(text, { size: 2000 })])]));
    deck.slides = [
      // 枠の下端はスライド外、文字はページ内。後続のページを押し出さず、文字も欠けない。
      createSlide("first", [box("title", 500000, "First page"), box("footer", 6300000, "Bottom of first page")]),
      { ...createSlide("hidden", [box("secret", 500000, "Hidden page")]), hidden: true },
      createSlide("second", [
        box("heading", 500000, "Second page"),
        createImage("picture", "image", createFrame(6000000, 3000000, 2000000, 2000000)),
      ]),
    ];
    await preparePage(page);
    const html = await page.evaluate(([d, urls]) => window.ptica.printDocument(d, urls), [deck, images] as const);
    assert.ok(html.includes("data:image/png;base64,"), "画像を埋め込む");
    assert.ok(!/<link|<script|src="(?!data:)/u.test(html), "外部のCSS・スクリプト・画像に依存しない");
    // 同じ並べ方を画面の描画から作ったPDFと比べる（検証済みの並べ方）。
    await page.evaluate(([d, urls]) => window.ptica.renderDeck({ ...d, slides: d.slides.filter((s) => !s.hidden) }, urls, 1280), [
      deck,
      images,
    ] as const);
    const screen = await page.evaluate(
      async (data) => window.ptica.renderPdf(data, 1280),
      (await page.pdf({ width: "1280px", height: "720px", printBackground: true })).toString("base64"),
    );
    await page.setContent(html);
    await page.evaluate(() => document.fonts.ready);
    const pdf = await page.pdf({ preferCSSPageSize: true, printBackground: true });
    const pages = await page.evaluate((data) => window.ptica.renderPdf(data, 1280), pdf.toString("base64"));
    assertPrintedPages(pages, screen, ["First pageBottom of first page", "Second page"], { width: 1280, height: 720 });
    const second = PNG.sync.read(Buffer.from(pages[1]!.png.split(",")[1]!, "base64"));
    // 画像の中央（スライド上の6000000+1000000 EMU付近）が画像の色になる。
    const at = (Math.round((4000000 / 6858000) * 720) * second.width + Math.round((7000000 / 12192000) * 1280)) * 4;
    assert.deepEqual([...second.data.subarray(at, at + 3)], [220, 20, 60], "画像を印刷する");
  });
}

test("pdf-print-check: printDeckは画面に出さない枠で印刷画面を開き、印刷後に枠を外す", async ({ page }) => {
  const deck = createEmptyDeck();
  deck.theme.fonts = { major: { latin: "sans-serif", eastAsian: "sans-serif" }, minor: { latin: "sans-serif", eastAsian: "sans-serif" } };
  deck.slides = [createSlide("one"), { ...createSlide("hidden"), hidden: true }, createSlide("two")];
  await preparePage(page);
  const result = await page.evaluate((d) => window.ptica.printDeck(d), deck);
  assert.deepEqual(result, { prints: 1, pages: 2, title: "印刷の確認", removed: true });
});

test("pdf-print-check: 背景・図形・表の画像も自己完結を確認して印刷する", async ({ page, browser }) => {
  const deck = createEmptyDeck();
  deck.slideSize = { cx: 960 * 9525, cy: 540 * 9525 };
  deck.assets = [{ id: "image", kind: "image", mimeType: "image/png", uri: "test.png", pixelWidth: 10, pixelHeight: 10 }];
  const fill = { kind: "image", assetId: "image", crop: { top: 0, bottom: 0, left: 0, right: 0 } } as const;
  const frame = createFrame(0, 0, deck.slideSize.cx, deck.slideSize.cy);
  const table = createTable("table", frame, 1, 1);
  table.cells[0]!.fill = fill;
  const slides = [
    { ...createSlide("background"), background: fill },
    createSlide("shape-slide", [createShape("shape", "rect", frame, { fill, line: { kind: "none" } })]),
    createSlide("table-slide", [table]),
  ];
  const raster = new PNG({ width: 10, height: 10 });
  for (let i = 0; i < raster.data.length; i += 4) raster.data.set([220, 20, 60, 255], i);
  const dataUrl = `data:image/png;base64,${PNG.sync.write(raster).toString("base64")}`;
  await preparePage(page);
  const blobUrl = await page.evaluate(async (url) => URL.createObjectURL(await (await fetch(url)).blob()), dataUrl);
  try {
    for (const slide of slides) {
      deck.slides = [slide];
      for (const url of [blobUrl, "https://example.invalid/image.png"])
        await assert.rejects(
          page.evaluate(([d, url]) => window.ptica.printDocument(d, { image: url }), [deck, url] as const),
          /Printing requires images as PNG, JPEG, GIF, or SVG data URLs\./u,
          `${slide.id}の外部参照を残さない`,
        );
      await assert.rejects(
        page.evaluate((d) => window.ptica.printDocument(d, { image: "data:image/png;base64,AA==" }), deck),
        `${slide.id}の画像が壊れていれば出力を中止する`,
      );
      assert.equal(await page.locator(".cx-slide").count(), 0, "失敗後に描画を残さない");
    }
    deck.slides = slides;
    const html = await page.evaluate(([d, url]) => window.ptica.printDocument(d, { image: url }), [deck, dataUrl] as const);
    // 生成元の画像キャッシュやblob URLに頼れない別の環境で印刷する。
    const context = await browser.newContext();
    try {
      const printPage = await context.newPage();
      await printPage.setContent(html);
      const pdf = await printPage.pdf({ preferCSSPageSize: true, printBackground: true });
      const pages = await page.evaluate((data) => window.ptica.renderPdf(data, 960), pdf.toString("base64"));
      assert.equal(pages.length, 3);
      for (const p of pages) {
        const png = PNG.sync.read(Buffer.from(p.png.split(",")[1]!, "base64"));
        const at = (270 * png.width + 480) * 4;
        assert.deepEqual([...png.data.subarray(at, at + 3)], [220, 20, 60], "別の環境でも画像の色を保つ");
      }
    } finally {
      await context.close();
    }
  } finally {
    await page.evaluate((url) => URL.revokeObjectURL(url), blobUrl);
  }
});
