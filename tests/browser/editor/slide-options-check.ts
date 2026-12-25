import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import type { ChartElement } from "@ptica/extension-chart";
import type { ImageElement, ShapeElement } from "@ptica/extension-office/model";
import { strFromU8, unzipSync } from "fflate";
import { getDocument } from "pdfjs-dist/legacy/build/pdf.mjs";
import type { Page } from "playwright";
import { expect } from "playwright/test";
import { PNG } from "pngjs";
import {
  chooseFillKind,
  clickEditorButton,
  insertImageFile,
  insertWithTool,
  openFields,
  panelField,
  pinSlideSidebar,
  revealEditorControl,
  setEditorProperty,
} from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1700, height: 1100 } });

const SVG = Buffer.from(
  '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 50"><rect width="100" height="50" fill="#d62728"/></svg>',
);
const png = new PNG({ width: 40, height: 20 });
for (let i = 0; i < png.data.length; i += 4) png.data.set([0, 160, 60, 255], i);
const PNG_BYTES = PNG.sync.write(png);

const selected = <T>(page: Page) =>
  page.evaluate(() => {
    const pg = window.playground;
    return pg.canvas.editor.deck.slides[pg.canvas.state.slideIndex]!.elements.find((el) => el.id === pg.canvas.state.selection[0]);
  }) as Promise<T>;

const deckOf = (page: Page) => page.evaluate(() => window.playground.canvas.editor.deck);

async function choose(page: Page, run: () => Promise<void>, file: { name: string; mimeType: string; buffer: Buffer }) {
  const chooser = page.waitForEvent("filechooser");
  await run();
  await (await chooser).setFiles(file);
}

test("slide-options-check", async ({ context }) => {
  const page = await context.newPage();
  page.setDefaultTimeout(15000);
  const errors: string[] = [];
  page.on("pageerror", (error) => errors.push(String(error)));
  await page.goto(serverURL("playground"));
  await clickEditorButton(page, "スライドを追加");

  // SVGの挿入: 代替のPNGとSVGの2つのアセットを1回のUndoで登録し、描画はSVGを使う。
  const assets = (await deckOf(page)).assets.length;
  await insertImageFile(page, { name: "icon.svg", mimeType: "image/svg+xml", buffer: SVG });
  await page.waitForFunction((n) => window.playground.canvas.editor.deck.assets.length === n + 2, assets);
  const vector = await selected<ImageElement>(page);
  assert.ok(vector.vectorAssetId, "SVGの参照を持つ");
  const added = (await deckOf(page)).assets.slice(-2);
  assert.deepEqual(added.map((a) => a.mimeType).sort(), ["image/png", "image/svg+xml"]);
  assert.ok(Math.abs(vector.frame.cx / vector.frame.cy - 2) < 0.001, "viewBoxの縦横比で置く");
  await page.locator(`.pg-canvas [data-element-id="${vector.id}"] img`).waitFor();
  await clickEditorButton(page, "元に戻す");
  assert.equal((await deckOf(page)).assets.length, assets, "SVGのアセットも一緒に戻す");
  await clickEditorButton(page, "やり直す");
  await page.evaluate((id) => window.playground.canvas.select([id]), vector.id);

  // 画像の切り抜き
  const shapeField = page.getByLabel("切り抜く形", { exact: true });
  await (await revealEditorControl(page, shapeField)).selectOption("ellipse");
  assert.equal((await selected<ImageElement>(page)).geometry, "ellipse");
  const clip = await page
    .locator(`.pg-canvas [data-element-id="${vector.id}"] > div`)
    .first()
    .evaluate((node) => (node as HTMLElement).style.clipPath);
  assert.match(clip, /^path\(/);
  await clickEditorButton(page, "元に戻す");
  assert.equal((await selected<ImageElement>(page)).geometry, undefined);
  await page.evaluate((id) => window.playground.canvas.select([id]), vector.id);
  await (await revealEditorControl(page, page.getByLabel("切り抜く形", { exact: true }))).selectOption("ellipse");

  // The kind 画像 of a fill asks for a file, and the document changes once it is chosen.
  const shapeId = await page.evaluate(() => {
    const pg = window.playground;
    const slide = pg.canvas.editor.deck.slides[pg.canvas.state.slideIndex]!;
    pg.canvas.editor.transact({
      operations: [
        {
          type: "insertElement",
          slideId: slide.id,
          parentId: null,
          index: 99,
          element: {
            type: "shape",
            id: "fill-target",
            name: "塗り",
            role: "none",
            description: "",
            textBox: false,
            geometry: "ellipse",
            adjustments: {},
            frame: { x: 200000, y: 200000, cx: 2000000, cy: 1000000, rot: 0, flipH: false, flipV: false },
            fill: { kind: "solid", color: { kind: "theme", value: "accent1" } },
            line: { kind: "none" },
            text: null,
          },
        },
      ],
    });
    pg.canvas.select(["fill-target"]);
    return "fill-target";
  });
  await choose(
    page,
    async () => {
      await chooseFillKind(page, "塗りの色", "画像");
    },
    { name: "fill.png", mimeType: "image/png", buffer: PNG_BYTES },
  );
  await page.waitForFunction((id) => {
    const pg = window.playground;
    const el = pg.canvas.editor.deck.slides[pg.canvas.state.slideIndex]!.elements.find((e) => e.id === id);
    return el?.type === "shape" && el.fill.kind === "image";
  }, shapeId);
  const filled = await selected<ShapeElement>(page);
  assert.equal(filled.fill.kind, "image");
  await page.locator(`.pg-canvas [data-element-id="${shapeId}"] pattern image`).waitFor({ state: "attached" });

  // 静止画の出力に、SVGと画像の塗りが入る。
  const shot = await page.evaluate(async () => {
    const pg = window.playground;
    return Array.from(await pg.canvas.output.renderSlidePng(undefined, 640));
  });
  const image = PNG.sync.read(Buffer.from(shot));
  const pixel = (x: number, y: number) => [...image.data.subarray((y * image.width + x) * 4, (y * image.width + x) * 4 + 3)];
  const slideSize = (await deckOf(page)).slideSize;
  const at = (emu: number, size: number, px: number) => Math.round((emu / size) * px);
  const center = (el: { frame: { x: number; y: number; cx: number; cy: number } }) =>
    pixel(at(el.frame.x + el.frame.cx / 2, slideSize.cx, image.width), at(el.frame.y + el.frame.cy / 2, slideSize.cy, image.height));
  assert.deepEqual(center(filled), [0, 160, 60], "画像の塗りをPNGへ出す");
  assert.deepEqual(center(vector), [214, 39, 40], "SVGをPNGへ出す");

  // 非表示スライド: 発表で飛ばし、サムネイルに印を付ける。
  await clickEditorButton(page, "スライドを追加");
  await clickEditorButton(page, "スライドを追加");
  const slides = (await deckOf(page)).slides;
  const middle = slides.length - 2;
  const thumb = page.locator(`.pg-thumb[data-slide-id="${slides[middle]!.id}"]`);
  await thumb.click({ button: "right" });
  await page.getByRole("menuitem", { name: "発表で飛ばす", exact: true }).click();
  await page.waitForFunction((i) => window.playground.canvas.editor.deck.slides[i]!.hidden === true, middle);
  await page.locator(`.pg-thumb[data-slide-id="${slides[middle]!.id}"][data-hidden]`).waitFor({ state: "attached" });
  await page.evaluate((i) => window.playground.canvas.selectSlide(i), middle - 1);
  await clickEditorButton(page, "発表");
  const shown = () => page.locator(".pg-presentation .cx-slide").getAttribute("data-slide-id");
  assert.equal(await shown(), slides[middle - 1]!.id);
  await page.keyboard.press("ArrowRight");
  assert.equal(await shown(), slides[middle + 1]!.id, "非表示スライドを飛ばす");
  await page.keyboard.press("ArrowLeft");
  assert.equal(await shown(), slides[middle - 1]!.id);
  await page.keyboard.press("Escape");

  // フッターと日付: 文書の範囲で全スライドへ入れ、追加したスライドにも入る。
  await page.evaluate(() => window.playground.showScope("document"));
  await (await revealEditorControl(page, page.getByLabel("フッターを表示", { exact: true }))).check();
  await (await panelField(page, "フッターの文字")).fill("社外秘");
  await (await panelField(page, "フッターの文字")).press("Enter");
  await (await revealEditorControl(page, page.getByLabel("日付を表示", { exact: true }))).check();
  const withSlot = (kind: string) =>
    page.evaluate(
      (k) => window.playground.canvas.editor.deck.slides.filter((s) => s.elements.some((el) => el.placeholder?.kind === k)).length,
      kind,
    );
  const count = (await deckOf(page)).slides.length;
  assert.equal(await withSlot("footer"), count);
  assert.equal(await withSlot("date"), count);
  await clickEditorButton(page, "スライドを追加");
  assert.equal(await withSlot("footer"), count + 1, "追加したスライドにフッターが入る");
  const date = (await deckOf(page)).slides[0]!.elements.find((el) => el.placeholder?.kind === "date") as ShapeElement;
  assert.deepEqual(date.dateField, { type: "datetime1" });
  const today = new Date();
  const canvasText = await page.locator(".pg-canvas .cx-slide").first().textContent();
  assert.ok(canvasText?.includes(`${today.getFullYear()}/${today.getMonth() + 1}/${today.getDate()}`), "表示の時点の日付で描く");

  // The legend, the labels and the axes of a chart
  await insertWithTool(page, "グラフ", "棒");
  const chart = async () => (await selected<ChartElement>(page)).data;
  await (await revealEditorControl(page, page.getByLabel("凡例", { exact: true }))).selectOption("none");
  assert.equal((await chart()).legend, "none");
  const labels = await openFields(page, "ラベル: なし");
  await labels.getByLabel("ラベルに値を出す", { exact: true }).check();
  assert.deepEqual((await chart()).dataLabels, { value: true, category: false, percent: false });
  await labels.getByLabel("ラベルの位置", { exact: true }).selectOption("center");
  assert.equal((await chart()).dataLabels?.position, "center");
  // The popover stays open for the next setting, and its height follows what it offers.
  await labels.getByLabel("ラベルに項目名を出す", { exact: true }).check();
  await labels.getByRole("button", { name: "ラベルの区切りの候補", exact: true }).click();
  await page.getByRole("option", { name: "空白", exact: true }).click();
  assert.equal((await chart()).dataLabels?.separator, " ");
  await page.keyboard.press("Escape");
  await labels.waitFor({ state: "detached" });
  await setEditorProperty(page, "縦の軸の最大", "100");
  assert.equal((await chart()).valueAxis?.max, 100);
  await setEditorProperty(page, "縦の軸の最大", "");
  assert.equal((await chart()).valueAxis, undefined, "an empty limit is automatic, and leaves nothing in the document");
  await page.locator('.pg-properties [data-section="chart-axes"]').getByRole("radio", { name: "横の軸", exact: true }).click();
  await setEditorProperty(page, "横の軸の題", "月");
  assert.equal((await chart()).categoryAxis?.title, "月");

  // PPTXと文書の保存・再読込
  const download = page.waitForEvent("download");
  await clickEditorButton(page, "PowerPoint（.pptx）");
  const parts = unzipSync(readFileSync((await (await download).path())!));
  assert.ok(
    Object.keys(parts).some((name) => name.endsWith(".svg")),
    "SVGをメディアへ入れる",
  );
  const slideXml = Object.entries(parts)
    .filter(([name]) => /^ppt\/slides\/slide\d+\.xml$/.test(name))
    .map(([, data]) => strFromU8(data));
  assert.ok(slideXml.some((xml) => xml.includes("svgBlip") && xml.includes('prst="ellipse"')));
  assert.ok(slideXml.some((xml) => xml.includes('show="0"')));
  assert.ok(slideXml.every((xml) => xml.includes('type="ftr"')));
  const before = JSON.stringify(await deckOf(page));
  const saving = page.waitForEvent("download");
  await clickEditorButton(page, "保存");
  const archive = readFileSync((await (await saving).path())!);
  await page.reload();
  await choose(page, () => clickEditorButton(page, "文書を開く"), {
    name: "document.ptica",
    mimeType: "application/zip",
    buffer: archive,
  });
  await expect.poll(async () => JSON.stringify(await deckOf(page)), { message: "a document with SVG images opens again" }).toBe(before);
  assert.deepEqual(errors, []);
});

/** 検索・書式・発表の確認用の1枚。 */
const seed = (page: Page) =>
  page.evaluate(() => {
    const pg = window.playground;
    const style = {
      lang: "ja-JP",
      size: 2000,
      bold: false,
      italic: false,
      underline: "none",
      strike: false,
      baseline: 0,
      characterSpacing: 0,
      color: { kind: "rgb", value: "111111" },
      fonts: { latin: { kind: "theme", value: "minor" }, eastAsian: { kind: "theme", value: "minor" } },
    } as const;
    const paragraph = (text: string, link?: string) => ({
      align: "left" as const,
      level: 0,
      marginLeft: 0,
      indent: 0,
      lineSpacing: { kind: "percent" as const, value: 100000 },
      spaceBefore: { kind: "points" as const, value: 0 },
      spaceAfter: { kind: "points" as const, value: 0 },
      bullet: { kind: "none" as const },
      inlines: [{ type: "text" as const, text, style: link ? { ...style, link: { url: link } } : style }],
      endStyle: style,
    });
    const shape = (id: string, x: number, y: number, text: string, fill: string, link?: string) => ({
      type: "shape" as const,
      id,
      name: id,
      role: "none" as const,
      description: "",
      textBox: false,
      geometry: "rect" as const,
      adjustments: {},
      frame: { x, y, cx: 3000000, cy: 900000, rot: 0, flipH: false, flipV: false },
      fill: { kind: "solid" as const, color: { kind: "rgb" as const, value: fill } },
      line: { kind: "none" as const },
      text: {
        insets: { left: 91440, top: 45720, right: 91440, bottom: 45720 },
        anchor: "top" as const,
        wrap: true,
        autofit: { kind: "none" as const },
        paragraphs: [paragraph(text, link)],
      },
    });
    const slide = (id: string, elements: ReturnType<typeof shape>[], notes = "", hidden = false) => ({
      id,
      background: { kind: "solid" as const, color: { kind: "rgb" as const, value: "FFFFFF" } },
      elements,
      notes,
      ...(hidden ? { hidden } : {}),
    });
    const rotated = shape("turned", 5000000, 3200000, "回転した文字", "FFFFFF");
    rotated.frame.rot = 5400000;
    pg.canvas.editor.transact({
      operations: [
        ...pg.canvas.editor.deck.slides.map((s) => ({ type: "deleteSlide" as const, slideId: s.id })),
        {
          type: "insertSlide",
          index: 0,
          slide: slide(
            "one",
            [
              shape("a", 500000, 500000, "売上の報告", "FF0000"),
              shape("b", 500000, 2000000, "売上の予測", "00FF00", "https://example.com/report"),
              rotated,
            ],
            "最初のノート",
          ),
        },
        { type: "insertSlide", index: 1, slide: slide("two", [shape("c", 500000, 500000, "飛ばす", "FFFFFF")], "隠すノート", true) },
        { type: "insertSlide", index: 2, slide: slide("three", [shape("d", 500000, 500000, "最後の売上", "FFFFFF")], "最後のノート") },
      ],
    });
    pg.canvas.selectSlide(0);
  });

test("slide-options-check: 検索・書式のコピー・ルーラー・発表者の画面・PDF", async ({ context }) => {
  const page = await context.newPage();
  page.setDefaultTimeout(15000);
  const errors: string[] = [];
  page.on("pageerror", (error) => errors.push(String(error)));
  await page.goto(serverURL("playground"));
  await seed(page);
  const text = (id: string) =>
    page.evaluate((elementId) => {
      const pg = window.playground;
      for (const slide of pg.canvas.editor.deck.slides)
        for (const el of slide.elements)
          if (el.id === elementId && el.type === "shape")
            return el.text!.paragraphs[0]!.inlines.map((i) => (i.type === "text" ? i.text : "")).join("");
      return undefined;
    }, id);
  const element = (id: string) =>
    page.evaluate((elementId) => {
      const pg = window.playground;
      return pg.canvas.editor.deck.slides.flatMap((s) => s.elements).find((el) => el.id === elementId) as ShapeElement;
    }, id);
  const select = (id: string) => page.evaluate((elementId) => window.playground.canvas.select([elementId]), id);
  const center = async (id: string) => {
    const box = (await page.locator(`.pg-canvas .cx-element[data-element-id="${id}"]`).boundingBox())!;
    return { x: box.x + box.width / 2, y: box.y + box.height / 2 };
  };

  // The find panel and the parts that the system draws take the colors of a dark theme.
  await page.addStyleTag({
    content:
      "html{--vscode-editorWidget-background:#1e1e1e;--vscode-input-background:#3c3c3c;--vscode-foreground:#cccccc;--vscode-panel-border:#454545}",
  });
  await page.evaluate(() => {
    document.body.classList.add("vscode-dark");
    window.playground.canvas.find.open(true);
  });
  const themed = await page.evaluate(() => {
    const css = (selector: string) => getComputedStyle(document.querySelector(selector)!);
    return {
      panel: css(".pg-find").backgroundColor,
      text: css(".pg-find").color,
      field: css('.pg-find input[type="text"]').backgroundColor,
      scheme: css(".pg-find").colorScheme,
    };
  });
  assert.deepEqual(themed, { panel: "rgb(30, 30, 30)", text: "rgb(204, 204, 204)", field: "rgb(60, 60, 60)", scheme: "dark" });
  await page.getByLabel("検索を閉じる", { exact: true }).click();
  await page.evaluate(() => document.body.classList.remove("vscode-dark"));

  // 検索と置換
  await page.locator(".pg-canvas").focus();
  await page.keyboard.press("Control+f");
  const query = page.getByLabel("検索する文字", { exact: true });
  await query.fill("売上");
  const count = page.locator(".pg-find-count");
  await page.waitForFunction(() => document.querySelector(".pg-find-count")?.textContent === "1 / 3");
  assert.equal(await page.locator(".pg-find-hit").count(), 1, "一致に印を付ける");
  assert.equal(await query.evaluate((node) => node === document.activeElement), true, "検索語の入力を続けられる");
  await query.press("Enter");
  assert.equal(await count.textContent(), "2 / 3");
  await query.press("Enter");
  assert.equal(await count.textContent(), "3 / 3");
  const slideId = () => page.evaluate(() => window.playground.canvas.state.slideId);
  assert.equal(await slideId(), "three", "別のスライドの一致へ移る");
  await query.press("Shift+Enter");
  await query.press("Shift+Enter");
  await page.evaluate(() => window.playground.canvas.find.open(true));
  await page.getByLabel("置き換える文字", { exact: true }).fill("収益");
  await page.getByRole("button", { name: "置換", exact: true }).click();
  assert.equal(await text("a"), "収益の報告", "現在の一致だけを置き換える");
  assert.equal(await text("b"), "売上の予測");
  await page.getByRole("button", { name: "すべて置換", exact: true }).click();
  assert.equal(await text("d"), "最後の収益");
  await page.waitForFunction(() => document.querySelector(".pg-find-count")?.textContent === "見つかりません");
  await clickEditorButton(page, "元に戻す");
  assert.equal(await text("b"), "売上の予測", "すべて置換は1回で戻る");
  await page.getByLabel("検索を閉じる", { exact: true }).click();
  assert.equal(await page.locator(".pg-find-hit").count(), 0);

  // The brush pastes the format once after a press of its button.
  await page.evaluate(() => window.playground.canvas.selectSlide(0));
  await select("a");
  await clickEditorButton(page, "書式をコピー");
  const b = await center("b");
  await page.mouse.click(b.x, b.y);
  assert.deepEqual((await element("b")).fill, (await element("a")).fill, "クリックした図形へ書式を写す");
  assert.equal(await text("b"), "売上の予測", "文字の内容は変えない");
  const turned = await center("turned");
  await page.mouse.click(turned.x, turned.y);
  assert.notDeepEqual((await element("turned")).fill, (await element("a")).fill, "1回で終わる");
  await clickEditorButton(page, "元に戻す");
  await page.locator(".pg-canvas").focus();
  await select("turned");
  await page.keyboard.press("Control+Shift+c");
  await select("b");
  await page.keyboard.press("Control+Shift+v");
  assert.deepEqual((await element("b")).fill, (await element("turned")).fill, "キー操作で写す");
  await clickEditorButton(page, "元に戻す");

  // The toolbar lies over a slide larger than the view, and scrolling brings the bottom of the slide out from under it.
  await page.setViewportSize({ width: 1700, height: 700 });
  await page.evaluate(() => window.playground.canvas.view.setZoom(1.5));
  // サムネイルは別タスクで描くので、一覧を開いてから中身が戻ることを確かめる。
  await pinSlideSidebar(page);
  await page.locator('.pg-thumb[aria-current="true"] .cx-element').first().waitFor({ state: "attached" });
  const dock = (await page.locator(".pg-toolbar").boundingBox())!;
  const slideBox = (await page.locator(".pg-canvas").boundingBox())!;
  assert.ok(slideBox.y + slideBox.height > dock.y, "the toolbar takes no row of its own");
  await page.locator(".pg-stage").evaluate((node) => {
    node.scrollTop = node.scrollHeight;
  });
  const scrolled = (await page.locator(".pg-canvas").boundingBox())!;
  assert.ok(scrolled.y + scrolled.height <= dock.y + 1, "the bottom of the slide scrolls above the toolbar");
  await page.locator(".pg-stage").evaluate((node) => {
    node.scrollTop = 0;
  });
  await page.evaluate(() => window.playground.canvas.view.setZoom("fit"));
  await page.setViewportSize({ width: 1700, height: 1100 });

  // ルーラーとグリッド線
  await clickEditorButton(page, "ルーラー");
  // 表示メニューは項目を押しても閉じず、続けて切り替えられる。
  const viewMenu = page.locator('details.pg-menu[data-command-menu="表示"]');
  const menuOpen = () => viewMenu.evaluate((node) => (node as HTMLDetailsElement).open);
  assert.equal(await menuOpen(), true, "項目を押しても閉じない");
  await page.getByRole("button", { name: "グリッド線", exact: true }).click();
  await page.getByRole("button", { name: "グリッドに吸い付く", exact: true }).click();
  assert.equal(await menuOpen(), true);
  await page.locator(".pg-ruler-top").waitFor();
  // 切り替えの状態が見た目で分かる。
  const toggle = page.getByRole("button", { name: "グリッドに吸い付く", exact: true, includeHidden: true });
  const mark = () => toggle.evaluate((node) => getComputedStyle(node, "::after").content);
  assert.match(await mark(), /✓/, "有効な項目に印を付ける");
  await clickEditorButton(page, "グリッドに吸い付く");
  assert.equal(await mark(), "none", "もう一度押すと解除して印を消す");
  await clickEditorButton(page, "グリッドに吸い付く");
  // ルーラーは編集画面のテーマの色で描く（変数の変更だけで描き直す）。
  const rulerPixel = () =>
    page
      .locator(".pg-ruler-top")
      .evaluate((node) => [...(node as HTMLCanvasElement).getContext("2d")!.getImageData(1, 1, 1, 1).data].slice(0, 3));
  const light = await rulerPixel();
  await page.evaluate(() => {
    document.querySelector<HTMLElement>("[data-slide-editor]")!.style.setProperty("--pg-canvas", "rgb(10, 20, 30)");
    document.body.classList.add("vscode-dark");
  });
  await page.waitForFunction(() => {
    const canvas = document.querySelector<HTMLCanvasElement>(".pg-ruler-top")!;
    return canvas.getContext("2d")!.getImageData(1, 1, 1, 1).data[0] === 10;
  });
  assert.notDeepEqual(await rulerPixel(), light);
  assert.deepEqual(await rulerPixel(), [10, 20, 30]);
  await page.evaluate(() => {
    document.querySelector<HTMLElement>("[data-slide-editor]")!.style.removeProperty("--pg-canvas");
    document.body.classList.remove("vscode-dark");
  });
  await page.locator(".pg-stage").click({ position: { x: 4, y: 40 } });
  assert.equal(await menuOpen(), false, "外側のクリックで閉じる");
  await page.locator(".pg-ruler-left").waitFor();
  assert.ok(await page.locator(".pg-grid").isVisible());
  assert.match(await page.locator(".pg-grid").evaluate((node) => (node as HTMLElement).style.backgroundImage), /linear-gradient/);
  assert.equal(
    await page.locator(".pg-grid").evaluate((node) => getComputedStyle(node).mixBlendMode),
    "difference",
    "暗いスライドでも線が見える",
  );
  await select("a");
  const from = await center("a");
  await page.mouse.move(from.x, from.y);
  await page.mouse.down();
  await page.mouse.move(from.x + 53, from.y + 31, { steps: 6 });
  await page.mouse.up();
  const moved = (await element("a")).frame;
  const deck = await deckOf(page);
  assert.equal(Math.abs((moved.x - deck.slideSize.cx / 2) % 180000), 0, "移動はグリッドへ寄せる");
  assert.notEqual(moved.x, 500000);
  // The marks of the indent show while text is edited. A drag changes the paragraph and gives the focus back to the text.
  await page.evaluate(() => window.playground.canvas.startEditing("b"));
  const marker = page.locator('[data-marker="first"]');
  await marker.waitFor();
  await (await panelField(page, "文字の大きさ(pt)")).focus();
  const box = (await marker.boundingBox())!;
  await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2);
  await page.mouse.down();
  await page.mouse.move(box.x + box.width / 2 + 60, box.y + box.height / 2, { steps: 4 });
  await page.mouse.up();
  const indent = (await element("b")).text!.paragraphs[0]!.indent;
  assert.ok(indent > 0 && indent % 36000 === 0, "1行目の位置を0.1cm刻みで動かす");
  await page.keyboard.press("Escape");
  assert.equal(await marker.isVisible(), false);
  await clickEditorButton(page, "ルーラー");
  await clickEditorButton(page, "グリッド線");
  await clickEditorButton(page, "グリッドに吸い付く");
  assert.equal(await page.locator(".pg-ruler-top").isVisible(), false);

  // The presenter's view: the notes, the next slide, the timer, and the window of the audience in step with it.
  await page.evaluate(() => window.playground.canvas.selectSlide(0));
  await clickEditorButton(page, "発表者の画面");
  const notes = page.locator(".pg-presenter-notes");
  assert.equal(await notes.textContent(), "最初のノート");
  const next = () => page.locator(".pg-presenter-next .cx-slide").getAttribute("data-slide-id");
  assert.equal(await next(), "three", "非表示スライドを次に出さない");
  assert.match((await page.locator(".pg-presenter-timer").textContent())!, /^\d\d:\d\d$/);
  // The document is open in the light theme here.
  const presenterGround = await page
    .getByRole("button", { name: "全画面", exact: true })
    .evaluate((node) => getComputedStyle(node).backgroundColor.match(/\d+/g)!.map(Number));
  assert.ok(Math.max(...presenterGround.slice(0, 3)) < 64, `the presenter's controls stay dark in every theme: ${presenterGround}`);
  const popup = page.waitForEvent("popup");
  await page.getByRole("button", { name: "聞く人の画面を開く", exact: true }).click();
  const audience = await popup;
  await audience.locator('.cx-slide[data-slide-id="one"]').waitFor();
  await page.keyboard.press("ArrowRight");
  assert.equal(await notes.textContent(), "最後のノート");
  await audience.locator('.cx-slide[data-slide-id="three"]').waitFor();
  await page.keyboard.press("b");
  await audience.locator(".cx-slide").waitFor({ state: "detached" });
  await page.keyboard.press("b");
  const closed = audience.waitForEvent("close");
  await page.keyboard.press("Escape");
  await closed;
  assert.equal(await page.locator(".pg-presentation").count(), 0);

  // セクションの参照を保ったまま非表示スライドをPDFから除く。
  await page.evaluate(() => {
    const pg = window.playground;
    const [turned] = pg.canvas.editor.deck.slides[0]!.elements.slice(-1) as ShapeElement[];
    const [paragraph] = turned!.text!.paragraphs;
    const linked = ["three", "two"].map((slideId) => ({
      type: "text" as const,
      text: `→${slideId}`,
      style: { ...paragraph!.endStyle, link: { slideId } },
    }));
    const result = pg.canvas.editor.transact({
      operations: [
        { type: "setDeckProps", props: { sections: [{ id: "section", name: "本文", slideIds: ["one", "two", "three"] }] } },
        { type: "replaceText", elementId: turned!.id, from: 0, to: 0, paragraphs: [{ ...paragraph!, inlines: linked }] },
      ],
    });
    if (!result.ok) throw new Error(JSON.stringify(result.errors));
  });
  // PDFの文字とリンク
  const bytes = await page.evaluate(async () => {
    const pg = window.playground;
    return Array.from(await pg.canvas.output.exportPdf(1280));
  });
  const pdf = await getDocument({ data: new Uint8Array(bytes), verbosity: 0 }).promise;
  assert.equal(pdf.numPages, 2, "非表示スライドを含めない");
  const first = await pdf.getPage(1);
  const content = await first.getTextContent();
  const items = content.items.flatMap((item) => ("str" in item ? [item] : []));
  const joined = items.map((item) => item.str).join("");
  assert.ok(joined.includes("売上の予測"), `本文を検索できる: ${joined}`);
  const [, height] = [first.view[2]!, first.view[3]!];
  const body = items.find((item) => item.str.includes("売上の予測"))!;
  const expected = (2000000 / deck.slideSize.cy) * height;
  assert.ok(Math.abs(height - body.transform[5]! - expected) < 30, "画像の文字の位置に重ねる");
  const vertical = items.find((item) => item.str.includes("回転"))!;
  assert.ok(Math.abs(vertical.transform[0]!) < 0.01 && Math.abs(vertical.transform[1]!) > 1, "回転した文字の向きを保つ");
  /** Where the links of a page lead: a URL, or a page counted from 1. A hidden slide has none. */
  const targets = async (from: typeof pdf) =>
    Promise.all(
      (await (await from.getPage(1)).getAnnotations()).map(async (link: { url?: string; dest?: string | unknown[] }) => {
        if (link.url) return link.url;
        const dest = typeof link.dest === "string" ? (await from.getDestination(link.dest))! : link.dest!;
        return (await from.getPageIndex(dest[0] as Parameters<typeof from.getPageIndex>[0])) + 1;
      }),
    );
  assert.deepEqual(await targets(pdf), ["https://example.com/report", 2]);

  // 編集中は入力案内を見せるが、印刷には含めない。
  await page.evaluate(() => {
    const pg = window.playground;
    const source = pg.canvas.editor.deck.slides[0]!.elements.find((el) => el.type === "shape" && el.text)! as ShapeElement;
    const empty = structuredClone(source);
    empty.id = "empty-title";
    empty.placeholder = { kind: "title" };
    for (const paragraph of empty.text!.paragraphs) paragraph.inlines = [];
    const result = pg.canvas.editor.transact({
      operations: [{ type: "insertElement", slideId: "one", parentId: null, index: 0, element: empty }],
    });
    if (!result.ok) throw new Error(JSON.stringify(result.errors));
    pg.canvas.selectSlide(0);
  });
  assert.ok(await page.locator('.pg-canvas [data-element-id="empty-title"] .cx-placeholder-prompt').count());
  // 印刷用の文書でも、非表示スライドを除き、文字とリンクを保つ。
  const html = await page.evaluate(() => window.playground.canvas.output.createPrintDocument());
  assert.ok(!html.includes("cx-placeholder-prompt"), "編集用の案内と点線枠を印刷しない");
  const printPage = await page.context().newPage();
  try {
    await printPage.setContent(html);
    await printPage.evaluate(() => document.fonts.ready);
    const printed = await getDocument({
      data: new Uint8Array(await printPage.pdf({ preferCSSPageSize: true, printBackground: true })),
      verbosity: 0,
    }).promise;
    assert.equal(printed.numPages, 2, "印刷用の文書にも非表示スライドを含めない");
    const printedFirst = await printed.getPage(1);
    const printedText = (await printedFirst.getTextContent()).items.flatMap((item) => ("str" in item ? [item.str] : [])).join("");
    assert.ok(printedText.includes("売上の予測"), `印刷した本文を検索できる: ${printedText}`);
    assert.ok(printedText.includes("回転"), "回転した文字も印刷する");
    assert.deepEqual(await targets(printed), ["https://example.com/report", 2], "a printed PDF keeps the links");
  } finally {
    await printPage.close();
  }
  // During IME composition in an empty placeholder, the prompt hides so that it does not overlap the composed text.
  const prompt = page.locator('.pg-canvas [data-element-id="empty-title"] > .cx-placeholder-prompt');
  await page.evaluate(() => window.playground.canvas.startEditing("empty-title"));
  const input = page.locator('.pg-canvas [data-element-id="empty-title"] [contenteditable="true"]');
  await input.waitFor();
  await prompt.waitFor({ state: "visible" });
  await input.dispatchEvent("compositionstart", { data: "" });
  await prompt.waitFor({ state: "hidden" });
  await input.dispatchEvent("compositionend", { data: "" });
  await prompt.waitFor({ state: "visible" });
  await input.press("Escape");
  assert.deepEqual(errors, []);
});
