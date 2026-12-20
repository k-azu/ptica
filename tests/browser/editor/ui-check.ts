import assert from "node:assert/strict";
import { mkdirSync } from "node:fs";
import type { StandardEditor } from "@ptica/editor-ui";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
} from "@ptica/extension-office/model";
import { expect } from "playwright/test";
import { PNG } from "pngjs";
import { closeSlideSidebar, hoverSlideSidebar } from "../../playwright/editor-controls.ts";
import { measurementFonts, serverURL, test } from "../../playwright/fixtures.ts";

test.use({
  viewport: { width: 1440, height: 960 },
  launchOptions: measurementFonts,
});

test("バブルの塗りなしは均一な市松模様、線なしは枠で示し、色を選び直せる", async ({ page }) => {
  await page.goto(serverURL("playground"));
  const deck = createEmptyDeck();
  deck.slides = [
    createSlide("swatches", [
      createShape("shape", "rect", createFrame(3000000, 2500000, 3000000, 2000000), {
        fill: { kind: "none" },
        line: { kind: "none" },
      }),
    ]),
  ];
  await page.evaluate((deck) => {
    const pg = window.playground;
    pg.replaceDocument(deck, {});
    pg.canvas.select(["shape"]);
  }, deck);
  const bubble = page.locator(".pg-bubble");
  const fill = bubble.getByLabel("塗りつぶし色", { exact: true });
  const line = bubble.getByLabel("枠線の色", { exact: true });
  mkdirSync("out", { recursive: true });
  for (const dark of [false, true]) {
    await page.evaluate((dark) => {
      document.body.style.setProperty("--vscode-editor-background", dark ? "#282830" : "#ffffff");
      document.body.style.setProperty("--vscode-foreground", dark ? "#e7e5ee" : "#282733");
      document.body.style.setProperty("--vscode-panel-border", dark ? "#46444f" : "#e4e3eb");
    }, dark);
    const pixels = PNG.sync.read(await fill.locator("..").locator("svg").screenshot());
    const pixel = (x: number, y: number) => [...pixels.data.subarray((y * pixels.width + x) * 4, (y * pixels.width + x) * 4 + 4)];
    assert.equal(pixels.width, 20);
    assert.deepEqual(pixel(4, 4), pixel(8, 8), "斜めに隣り合うマスは同じ色");
    assert.deepEqual(pixel(8, 4), pixel(4, 8), "逆側のマスも同じ色");
    assert.notDeepEqual(pixel(4, 4), pixel(8, 4), "隣り合うマスを描き分ける");
    assert.deepEqual(pixel(5, 4), pixel(4, 4), "マスの端に余計な罫線を描かない");
    assert.deepEqual(pixel(6, 4), pixel(8, 4), "4pxの境界でぼかさず色を切り替える");
    const strokePixels = PNG.sync.read(await line.locator("..").locator("svg").screenshot());
    const strokePixel = (x: number, y: number) => [...strokePixels.data.subarray((y * 20 + x) * 4, (y * 20 + x) * 4 + 4)];
    assert.notDeepEqual(strokePixel(4, 7), strokePixel(7, 7), "線なしは面を埋めず枠を描く");
    assert.deepEqual(strokePixel(7, 7), strokePixel(0, 0), "線なしの内側にネイティブの色見本を残さない");
    await bubble.screenshot({ path: `out/bubble-swatch-${dark ? "dark" : "light"}.png` });
  }
  for (const [input, none] of [
    [fill, "塗りなし"],
    [line, "線なし"],
  ] as const) {
    await input.focus();
    await page.keyboard.press("Enter");
    await page.getByRole("button", { name: "テーマ色 アクセント 2", exact: true }).click();
    await page.waitForFunction(() => !document.querySelector('.pg-bubble input[aria-expanded="true"]'));
    assert.equal(await input.getAttribute("data-empty"), null);
    await input.click();
    await page.getByRole("button", { name: none, exact: true }).click();
    assert.equal(await input.getAttribute("data-empty"), "true");
    await page.getByRole("button", { name: "元に戻す", exact: true }).click();
    assert.equal(await input.getAttribute("data-empty"), null, "色なしをUndoすると色見本へ戻る");
    await input.click();
    const alpha = page.locator(".pg-color-picker").getByLabel("不透明度(%)", { exact: true });
    await alpha.fill("0");
    await alpha.press("Enter");
    await page.keyboard.press("Escape");
    await page.mouse.move(0, 0);
    const transparent = PNG.sync.read(await input.locator("..").locator("svg").screenshot());
    const pixel = (x: number, y: number) => [...transparent.data.subarray((y * 20 + x) * 4, (y * 20 + x) * 4 + 4)];
    assert.deepEqual(pixel(4, 7), pixel(0, 0), "不透明度0%では色見本も透ける");
    assert.equal(await input.getAttribute("data-empty"), null, "透明な色と色なしを区別する");
  }
});

test("the bubble takes a font size between whole points without a status error", async ({ page }) => {
  await page.goto(serverURL("playground"));
  const deck = createEmptyDeck();
  deck.slides = [
    createSlide("sizes", [
      createTextBox("text", createFrame(3000000, 2500000, 3000000, 600000), createTextBody([createParagraph([createTextRun("本文")])])),
    ]),
  ];
  await page.evaluate((deck) => {
    const pg = window.playground;
    pg.replaceDocument(deck, {});
    pg.canvas.select(["text"]);
  }, deck);
  const size = page.locator(".pg-bubble").getByLabel("文字の大きさ(pt)", { exact: true });
  await size.fill("10.5");
  await size.press("Enter");
  await expect
    .poll(() =>
      page.evaluate(() => {
        const text = window.playground.canvas.editor.deck.slides[0]!.elements[0]!;
        return text.type === "shape" ? text.text?.paragraphs[0]?.inlines[0] : undefined;
      }),
    )
    .toMatchObject({ style: { size: 1050 } });
  await expect(size).toHaveValue("10.5");
  const status = page.locator(".pg-status");
  await expect(status).not.toHaveAttribute("data-error");
  await expect(status).not.toContainText("単位で入力してください");
});

test("表示・グラフメニューの文字と入力欄が揃い、重ならない", async ({ page }) => {
  await page.goto(serverURL("playground"));
  await page.evaluate(() => document.fonts.ready);
  mkdirSync("out", { recursive: true });
  const textBox = (selector: string) =>
    page.locator(selector).evaluate((node) => {
      const range = document.createRange();
      range.selectNodeContents(node.firstChild!);
      return range.getBoundingClientRect().toJSON() as { x: number; y: number; width: number; height: number };
    });
  for (const width of [1440, 420]) {
    await page.setViewportSize({ width, height: 800 });
    if (width < 640 && (await page.locator(".pg-inspector").isVisible()))
      await page.getByRole("button", { name: "プロパティの表示切替", exact: true }).click();
    const view = page.locator('[data-command-menu="表示"]');
    await view.locator("summary").click();
    const label = await textBox('[data-command-menu="表示"] label');
    const other = await textBox('[data-command-menu="表示"] button:first-child');
    const select = view.getByRole("combobox");
    const input = (await select.boundingBox())!;
    assert.ok(Math.abs(label.x - other.x) <= 1, "間隔のラベルと他の項目の文字開始位置を揃える");
    assert.ok(input.x >= label.x + label.width + 8, "ラベルとプルダウンの間に隙間を確保する");
    assert.ok(Math.abs(input.y + input.height / 2 - label.y - label.height / 2) <= 1, "ラベルと入力欄を上下中央に揃える");
    await select.selectOption("360000");
    assert.equal(await page.evaluate(() => window.playground.canvas.state.view.guides.gridSpacing), 360000);
    assert.ok(await select.isVisible(), "間隔を変更しても表示メニューを閉じない");
    assert.equal(await view.locator(".pg-menu-panel").evaluate((node) => node.scrollWidth <= node.clientWidth), true);
    await page.screenshot({ path: `out/ui-view-menu-${width}.png` });
    await page.keyboard.press("Escape");

    const chart = page.locator('[data-command-menu="グラフ"]');
    await chart.locator("summary").click();
    const kind = chart.getByRole("combobox", { name: "グラフの種類" });
    const button = chart.getByRole("button", { name: "グラフを挿入" });
    const kindBox = (await kind.boundingBox())!;
    const buttonBox = (await button.boundingBox())!;
    const panelBox = (await chart.locator(".pg-menu-panel").boundingBox())!;
    const fields = await chart.locator(".pg-fields").evaluate((node) => ({
      border: getComputedStyle(node).borderBottomWidth,
      overflow: node.scrollWidth > node.clientWidth,
    }));
    assert.equal(fields.border, "0px", "メニュー下端にプロパティ用の区切り線を出さない");
    assert.equal(fields.overflow, false);
    assert.ok(Math.abs(kindBox.x - buttonBox.x) <= 1 && Math.abs(kindBox.width - buttonBox.width) <= 1, "選択欄と挿入ボタンの左右を揃える");
    const gap = buttonBox.y - kindBox.y - kindBox.height;
    assert.ok(gap >= 8 && gap <= 12, "選択欄と挿入ボタンの間隔を揃える");
    const inset = kindBox.x - panelBox.x;
    assert.ok(Math.abs(panelBox.y + panelBox.height - buttonBox.y - buttonBox.height - inset) <= 1, "下端と左右の余白を揃える");
    assert.ok(panelBox.x >= 0 && panelBox.x + panelBox.width <= width, "狭い画面でもメニュー全体が収まる");
    await page.screenshot({ path: `out/ui-chart-menu-${width}.png` });
    await kind.selectOption("line");
    await button.click();
    assert.equal(await chart.getAttribute("open"), null);
    assert.equal(
      await page.evaluate(() => {
        const p = window.playground;
        const element = p.canvas.editor.deck.slides[p.canvas.state.slideIndex]!.elements.at(-1)!;
        return element.type === "custom" && element.extension === "ptica.chart" && (element.data as { kind: string }).kind;
      }),
      "line",
      "選択した種類のグラフを挿入する",
    );
    await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  }
});

test("ui-check", async ({ context }) => {
  const url = serverURL("playground");

  const page = await context.newPage();
  page.setDefaultTimeout(10000);
  const errors: string[] = [];
  page.on("pageerror", (error) => errors.push(error.message));
  await page.goto(url);
  for (const zoom of [1.5, 1.234, "fit"] as const) {
    await page.evaluate((value) => window.playground.canvas.view.setZoom(value), zoom);
    assert.equal(await page.getByLabel("表示倍率", { exact: true }).inputValue(), String(zoom), "APIからの倍率変更も表示へ反映する");
  }
  await page.evaluate(() => document.fonts.ready);
  mkdirSync("out", { recursive: true });
  await page.screenshot({ path: "out/ui-light.png" });
  const state = () =>
    page.evaluate(() => {
      const p = window.playground;
      return { deck: p.canvas.editor.deck, version: p.canvas.editor.version };
    });
  const before = await state();
  const menu = (label: string) => page.locator(`.pg-menu > summary[aria-label="${label}"]`);
  await menu("図形").click();
  await page.keyboard.press("Escape");
  assert.equal(await menu("図形").evaluate((node) => node === document.activeElement), true);
  assert.equal(await page.locator(".pg-menu[open]").count(), 0);
  await menu("メインメニュー").click();
  await page.keyboard.press("Home");
  assert.equal(
    await page.getByRole("button", { name: "文書を開く", exact: true }).evaluate((node) => node === document.activeElement),
    true,
  );
  await page.keyboard.press("Escape");
  await menu("メインメニュー").click();
  await page.getByRole("button", { name: "文書名を変更" }).click();
  await page.keyboard.press("Escape");
  assert.equal(await page.locator(".pg-menu[open]").count(), 0, "メニュー外をクリックすると閉じる");
  await menu("図形").click();
  await page.getByRole("button", { name: "四角形を挿入", exact: true }).click();
  assert.equal(await page.locator(".pg-menu[open]").count(), 0);
  assert.notDeepEqual((await state()).deck, before.deck);
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.deepEqual((await state()).deck, before.deck);
  await page.getByRole("button", { name: "表を挿入", exact: true }).click();
  const borderHeight = await page
    .locator('[data-table-border="row:0"]')
    .first()
    .evaluate((node) => parseFloat(getComputedStyle(node).height));
  assert.ok(borderHeight <= 8, "UIボタンのスタイルが表の罫線ハンドルを拡大しない");
  await menu("メインメニュー").click();
  await page.keyboard.press("Tab");
  assert.equal(
    await page.evaluate(() => document.activeElement?.closest(".pg-menu-panel") !== null),
    true,
    "表選択中もTabでメニュー項目へ移動できる",
  );
  await page.keyboard.press("Escape");
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.deepEqual((await state()).deck, before.deck);
  await page.getByRole("tab", { name: "ノート", exact: true }).click();
  await page.getByLabel("発表者ノート本文").fill("ノートの変更を保持");
  await page.getByRole("tab", { name: "デザイン", exact: true }).click();
  await page.getByRole("tab", { name: "ノート", exact: true }).click();
  assert.equal(await page.getByLabel("発表者ノート本文").inputValue(), "ノートの変更を保持");
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.deepEqual((await state()).deck, before.deck);
  await page.getByRole("tab", { name: "デザイン", exact: true }).click();
  await page.keyboard.press("ArrowRight");
  assert.equal(await page.getByRole("tab", { name: "ノート", exact: true }).getAttribute("aria-selected"), "true");
  await page.keyboard.press("End");
  assert.equal(await page.getByRole("tab", { name: "AI", exact: true }).getAttribute("aria-selected"), "true");
  await page.getByRole("tab", { name: "デザイン", exact: true }).click();
  const unchanged = await state();
  const slidesToggle = page.locator(".pg-slide-pin");
  const markers = page.locator(".pg-slide-markers");
  const marker = markers.locator("button").first();
  const slidePanel = page.getByRole("complementary", { name: "スライド一覧", exact: true });
  const workspace = page.getByRole("region", { name: "編集キャンバス", exact: true });
  assert.equal(await slidesToggle.getAttribute("aria-pressed"), "true", "A wide editor opens the slide list pinned.");
  await closeSlideSidebar(page);
  await workspace.hover();
  await slidePanel.waitFor({ state: "hidden" });
  const wide = await workspace.boundingBox();
  const canvasBeforePeek = await page.locator(".pg-canvas").boundingBox();
  const markersBox = (await markers.boundingBox())!;
  assert.ok(markersBox.x > wide!.x && markersBox.x + markersBox.width < wide!.x + wide!.width, "マーカーはキャンバスの内側に浮かぶ");
  assert.equal(await markers.evaluate((node) => getComputedStyle(node).position), "absolute");
  assert.equal(await markers.evaluate((node) => getComputedStyle(node).backgroundColor), "rgba(0, 0, 0, 0)");
  assert.equal((await marker.boundingBox())!.height, 12, "横線をコンパクトに並べる");
  assert.equal(await marker.evaluate((node) => getComputedStyle(node, "::before").width), "22px");
  await page.screenshot({ path: "out/ui-sidebar-markers.png" });
  await hoverSlideSidebar(page, marker);
  assert.equal(await slidesToggle.getAttribute("aria-expanded"), "true");
  assert.equal(await slidesToggle.getAttribute("aria-pressed"), "false");
  assert.ok(await slidePanel.isVisible());
  assert.deepEqual(await workspace.boundingBox(), wide, "一時表示ではキャンバスの領域を狭めない");
  assert.deepEqual(await page.locator(".pg-canvas").boundingBox(), canvasBeforePeek, "一時表示で表示倍率や位置を変えない");
  const panelBox = (await slidePanel.boundingBox())!;
  assert.ok(panelBox.width > 150 && panelBox.height > 100, "一時表示は幅と高さを持つ");
  assert.ok(panelBox.x <= markersBox.x && panelBox.x + panelBox.width >= markersBox.x + markersBox.width, "一覧がマーカーの領域を覆う");
  assert.equal(
    await marker.evaluate((node) => {
      const box = node.getBoundingClientRect();
      return Boolean(document.elementFromPoint(box.x + box.width / 2, box.y + box.height / 2)?.closest(".pg-slide-panel"));
    }),
    true,
    "マーカーより一覧を前面に表示する",
  );
  await slidePanel.hover({ position: { x: 30, y: 20 } });
  assert.ok(await slidePanel.isVisible(), "マーカーから一覧へ移動しても表示を保つ");
  await page.locator(".pg-thumb").first().click({ button: "right" });
  await page.getByRole("menuitem", { name: "スライドを複製", exact: true }).hover();
  assert.ok(await slidePanel.isVisible(), "一覧から右クリックメニューへ移動しても表示を保つ");
  await page.keyboard.press("Escape");
  await workspace.hover();
  await slidePanel.waitFor({ state: "hidden" });
  await hoverSlideSidebar(page, marker);
  await page.locator(".pg-thumb").first().locator(".cx-element").first().waitFor();
  await page.screenshot({ path: "out/ui-sidebar-hover.png" });
  await slidesToggle.click();
  assert.equal(await slidesToggle.getAttribute("aria-pressed"), "true");
  await workspace.hover();
  assert.ok(await slidePanel.isVisible(), "クリックで固定した後はカーソルを離しても閉じない");
  assert.ok((await workspace.boundingBox())!.width < wide!.width, "固定表示ではサイドバーの幅を確保する");
  await slidesToggle.focus();
  await page.keyboard.press("Enter");
  assert.ok(await slidePanel.isVisible(), "固定解除直後は一時表示を保つ");
  await page.keyboard.press("Escape");
  await slidePanel.waitFor({ state: "hidden" });
  assert.equal(await marker.evaluate((node) => node === document.activeElement), true);
  await page.keyboard.press("Space");
  assert.ok(await slidePanel.isVisible(), "マーカーからキーボードで一時表示できる");
  await slidesToggle.focus();
  await page.keyboard.press("Enter");
  assert.equal(await slidesToggle.getAttribute("aria-pressed"), "true");
  assert.deepEqual(await state(), unchanged, "一覧の表示切替で文書や履歴を変えない");
  for (const width of [900, 600, 420]) {
    await page.setViewportSize({ width, height: 800 });
    // A window this narrow unpins the list, which would otherwise cover the slide and the menus.
    await expect.poll(() => slidesToggle.getAttribute("aria-pressed"), { message: `the list unpins at ${width}px` }).toBe("false");
    await workspace.hover();
    await slidePanel.waitFor({ state: "hidden" });
    const inspectorToggle = page.getByRole("button", { name: "プロパティの表示切替", exact: true });
    if ((await inspectorToggle.getAttribute("aria-expanded")) === "true") await inspectorToggle.click();
    // The check is that nothing overflows after the layout changes, which a wait on a state cannot show.
    await page.waitForTimeout(100);
    assert.equal(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth), true, `横にはみ出さない: ${width}`);
    for (const selector of [".pg-header-actions", ".pg-toolbar", ".pg-dock > select", ".pg-canvas"]) {
      const box = await page.locator(selector).boundingBox();
      assert.ok(box && box.x >= 0 && box.x + box.width <= width + 1, `${width}: ${selector} ${JSON.stringify(box)}`);
    }
    const present = page.getByRole("button", { name: "発表を開始", exact: true });
    assert.equal(
      await present.locator(".pg-button-label").evaluate((node) => {
        const range = document.createRange();
        range.selectNodeContents(node);
        return range.getClientRects().length;
      }),
      1,
      "狭い画面でも発表ボタンの文字を折り返さない",
    );
    const header = (await page.locator(".pg-header").boundingBox())!;
    const presentBox = (await present.boundingBox())!;
    assert.ok(presentBox.y >= header.y && presentBox.y + presentBox.height <= header.y + header.height, "発表ボタンがヘッダー内に収まる");
    await menu("書き出す").click();
    assert.ok(await page.getByRole("button", { name: "PPTX をダウンロード", exact: true }).isVisible());
    await page.keyboard.press("Escape");
    await page.getByRole("button", { name: "プロパティの表示切替", exact: true }).click();
    assert.ok(await page.getByRole("tab", { name: "デザイン", exact: true }).isVisible());
    await page.getByRole("button", { name: "プロパティの表示切替", exact: true }).click();
    await page.screenshot({ path: `out/ui-${width}.png` });
  }
  assert.deepEqual(await state(), unchanged);
  await page.setViewportSize({ width: 1440, height: 960 });
  await hoverSlideSidebar(page, marker);
  await slidesToggle.click();
  await page.getByRole("button", { name: "プロパティの表示切替", exact: true }).click();
  // Lets the editor refit the canvas to the wider window, which it does from a ResizeObserver, before the slide is captured.
  await page.waitForTimeout(200);
  const slideImage = async () => {
    const box = (await page.locator(".pg-canvas .cx-slide").boundingBox())!;
    // 小数pxの枠を切り上げるとスライド外の背景が1行混ざるため、内側のピクセルだけを比較する。
    const x = Math.ceil(box.x),
      y = Math.ceil(box.y);
    return page.screenshot({ clip: { x, y, width: Math.floor(box.x + box.width) - x, height: Math.floor(box.y + box.height) - y } });
  };
  const lightSlide = await slideImage();
  await page.evaluate(() => {
    for (const [key, value] of Object.entries({
      "editor-background": "#1e1e1e",
      "sideBar-background": "#252526",
      "input-background": "#313134",
      foreground: "#eeeeee",
      descriptionForeground: "#b5b5bd",
      "panel-border": "#3b3b40",
    }))
      document.body.style.setProperty(`--vscode-${key}`, value);
  });
  // The check is that the slide draws the same after the theme change, which a wait on a state cannot show.
  await page.waitForTimeout(300);
  await page.screenshot({ path: "out/ui-dark.png" });
  assert.deepEqual(await slideImage(), lightSlide, "テーマを変えてもスライドは同じ描画");
  assert.deepEqual(errors, []);
  console.log("UI: メニュー・キーボード・挿入/Undo・ノート・タブ・狭い幅・テーマ切替が合格");
});

test("多数の浮かぶマーカーでも現在位置・キーボード・スクロールを保つ", async ({ context }) => {
  const page = await context.newPage();
  await page.goto(serverURL("playground"));
  await page.evaluate(() => {
    const p = window.playground;
    const deck = p.canvas.editor.deck;
    const slides = Array.from({ length: 100 }, (_, index) => ({ ...deck.slides[0]!, id: `marker-${index}`, elements: [] }));
    p.replaceDocument({ ...deck, slides }, {});
    p.canvas.selectSlide(99);
  });
  await closeSlideSidebar(page);
  const pin = page.locator(".pg-slide-pin");
  const panel = page.locator(".pg-slide-panel");
  const nav = page.locator(".pg-slide-markers");
  await page.locator(".pg-workspace").hover();
  await panel.waitFor({ state: "hidden" });
  const navBox = (await nav.boundingBox())!;
  const last = page.locator('.pg-slide-marker[data-slide-id="marker-99"]');
  const lastBox = (await last.boundingBox())!;
  assert.ok(lastBox.y >= navBox.y && lastBox.y + lastBox.height <= navBox.y + navBox.height, "現在位置を可視範囲へスクロールする");
  assert.equal(await last.getAttribute("aria-current"), "true");
  assert.ok(await nav.evaluate((node) => node.scrollHeight > node.clientHeight), "多いマーカーは領域内でスクロールできる");
  await last.focus();
  await page.keyboard.press("Home");
  const first = page.locator('.pg-slide-marker[data-slide-id="marker-0"]');
  assert.equal(await first.getAttribute("aria-current"), "true");
  assert.equal(await first.evaluate((node) => node === document.activeElement), true);
  await page.keyboard.press("End");
  assert.equal(await last.getAttribute("aria-current"), "true");
  await page.keyboard.press("Enter");
  assert.equal(await pin.evaluate((node) => node === document.activeElement), true, "Enterで一覧内の操作へ移れる");
  await page.keyboard.press("Escape");
  await panel.waitFor({ state: "hidden" });
  assert.equal(await last.evaluate((node) => node === document.activeElement), true);
  await page.mouse.move(500, 500);
  await hoverSlideSidebar(page, last);
  assert.equal(
    await last.evaluate((node) => {
      const bounds = node.getBoundingClientRect();
      return Boolean(document.elementFromPoint(bounds.x + 16, bounds.y + 6)?.closest(".pg-slide-panel"));
    }),
    true,
    "多数のマーカーも一時表示の一覧で覆う",
  );
  await page.keyboard.press("Escape");
  const second = page.locator('.pg-slide-marker[data-slide-id="marker-1"]');
  await second.focus();
  await page.keyboard.press("Enter");
  assert.equal(await second.getAttribute("aria-current"), "true");
  await page.setViewportSize({ width: 420, height: 600 });
  const compact = (await nav.boundingBox())!;
  assert.ok(compact.y >= 54 && compact.y + compact.height <= 572, "狭い画面でもマーカーがキャンバスに収まる");
  await page.close();
});

test("ui-check: markers that do not fit keep the current slide in the middle and fade where more slides follow", async ({ context }) => {
  const page = await context.newPage();
  await page.goto(serverURL("playground"));
  const load = async (count: number) => {
    const deck = createEmptyDeck();
    deck.slides = Array.from({ length: count }, (_, i) => createSlide(`fade-${i}`));
    await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
    await closeSlideSidebar(page);
  };
  const select = (index: number) => page.evaluate((index) => window.playground.canvas.selectSlide(index), index);
  const nav = page.locator(".pg-slide-markers");
  const panel = page.locator(".pg-slide-panel");
  // Where the middle of the current marker lies in the visible height of the column, from 0 at its top to 1 at its bottom.
  const markers = () =>
    nav.evaluate((node) => {
      const bounds = node.getBoundingClientRect();
      const current = node.querySelector('[aria-current="true"]')!.getBoundingClientRect();
      return {
        place: ((current.top + current.bottom) / 2 - bounds.top) / node.clientHeight,
        offset: Math.abs((current.top + current.bottom) / 2 - (bounds.top + bounds.bottom) / 2),
        overflow: node.dataset.overflow,
        mask: getComputedStyle(node).maskImage,
      };
    });
  await load(100);
  await page.locator(".pg-workspace").hover({ position: { x: 600, y: 300 } });
  await panel.waitFor({ state: "hidden" });
  await select(0);
  let state = await markers();
  assert.equal(state.overflow, "end", "the first slide fades only the end below it");
  assert.notEqual(state.mask, "none");
  assert.ok(state.place < 0.1, "the first slide stays at the top");
  await select(50);
  state = await markers();
  assert.equal(state.overflow, "both");
  assert.ok(state.offset <= 1, "a slide in the middle of the deck stays in the middle of the column");
  await select(51);
  assert.ok((await markers()).offset <= 1, "moving one slide keeps the current marker in the middle");
  await select(99);
  state = await markers();
  assert.equal(state.overflow, "start");
  assert.ok(state.place > 0.9, "the last slide stays at the bottom");

  await hoverSlideSidebar(page, nav);
  await page.locator(".pg-slide-pin").click();
  await page.locator(".pg-workspace").hover({ position: { x: 600, y: 300 } });
  await select(60);
  await page.locator(".pg-slide-pin").click();
  await page.locator(".pg-workspace").hover({ position: { x: 600, y: 300 } });
  await panel.waitFor({ state: "hidden" });
  await expect
    .poll(async () => (await markers()).offset <= 1, { message: "a slide chosen while pinned is centered after unpinning" })
    .toBe(true);

  // At the first slide the column does not scroll when the markers go, so no scroll event clears the fade.
  await select(0);
  assert.equal((await markers()).overflow, "end");
  await page.evaluate(() => {
    const canvas = window.playground.canvas;
    canvas.execute(canvas.editor.deck.slides.map((slide) => ({ type: "deleteSlide", slideId: slide.id })));
  });
  assert.deepEqual(
    await nav.evaluate((node) => [node.dataset.overflow, getComputedStyle(node).maskImage]),
    [undefined, "none"],
    "an empty deck shows its placeholder without fading",
  );
  await load(5);
  state = await markers();
  assert.equal(state.overflow, undefined, "markers that fit do not fade");
  assert.equal(state.mask, "none");
  await page.close();
});

test("ルーラーと浮かぶマーカー・一時表示の一覧が重ならない", async ({ context }) => {
  const page = await context.newPage();
  await page.goto(serverURL("playground"));
  await page.getByRole("button", { name: "プロパティの表示切替", exact: true }).click();
  await closeSlideSidebar(page);
  const panel = page.locator(".pg-slide-panel");
  const nav = page.locator(".pg-slide-markers");
  const workspace = page.locator(".pg-workspace");
  await workspace.hover({ position: { x: (await workspace.boundingBox())!.width - 24, y: 80 } });
  await panel.waitFor({ state: "hidden" });
  for (const count of [2, 100]) {
    await page.evaluate((count) => {
      const p = window.playground;
      const deck = p.canvas.editor.deck;
      p.replaceDocument(
        { ...deck, slides: Array.from({ length: count }, (_, i) => ({ ...deck.slides[0]!, id: `ruler-nav-${i}`, elements: [] })) },
        {},
      );
      p.canvas.selectSlide(0);
    }, count);
    await closeSlideSidebar(page);
    for (const width of [1440, 420]) {
      await page.setViewportSize({ width, height: 600 });
      await page.evaluate(() => window.playground.canvas.view.setZoom("fit"));
      await page.evaluate(() => new Promise<void>((resolve) => requestAnimationFrame(() => resolve())));
      const marker = nav.locator("button").first();
      const off = (await nav.boundingBox())!;
      const canvas = await page.locator(".pg-canvas").boundingBox();
      for (const rulers of [true, false]) {
        await page.evaluate((rulers) => window.playground.canvas.view.setGuides({ rulers }), rulers);
        const box = (await nav.boundingBox())!;
        if (rulers) {
          const left = (await page.locator(".pg-ruler-left").boundingBox())!;
          const top = (await page.locator(".pg-ruler-top").boundingBox())!;
          assert.ok(box.x >= left.x + left.width + 8, "マーカーのホバー領域も縦ルーラーから離す");
          assert.ok(box.y >= top.y + top.height + 8, "多数のマーカーも横ルーラーから離す");
        } else assert.deepEqual(box, off, "ルーラーを隠すとマーカーは元の位置と高さへ戻る");
        assert.deepEqual(await page.locator(".pg-canvas").boundingBox(), canvas, "ルーラーの切替でキャンバスの位置と倍率を変えない");
        await hoverSlideSidebar(page, marker);
        await panel.waitFor({ state: "visible" });
        if (rulers) {
          const bounds = (await panel.boundingBox())!;
          const top = (await page.locator(".pg-ruler-top").boundingBox())!;
          const left = (await page.locator(".pg-ruler-left").boundingBox())!;
          assert.ok(bounds.y >= top.y + top.height + 8, "一時表示の一覧は横ルーラーを覆わない");
          assert.ok(bounds.x >= left.x + left.width + 8, "一時表示の一覧は縦ルーラーを覆わない");
          assert.ok(bounds.x + bounds.width <= width, "狭い画面でも一覧がはみ出さない");
          if (width === 1440 && count === 2) await page.screenshot({ path: "out/ui-sidebar-rulers.png" });
        }
        await workspace.hover({ position: { x: (await workspace.boundingBox())!.width - 24, y: 80 } });
        await panel.waitFor({ state: "hidden" });
      }
    }
  }
  await page.close();
});

test("文書名の入力・ホスト連携・ヘッダーの配置", async ({ page }) => {
  await page.goto(serverURL("playground"));
  const title = page.getByRole("button", { name: "文書名を変更" });
  const input = page.getByRole("textbox", { name: "文書名（拡張子を除く）" });
  const before = await title.textContent();
  await title.click();
  await input.fill("取り消す名前");
  await input.press("Escape");
  assert.equal(await title.textContent(), before);
  await title.click();
  await input.fill("四半期報告");
  await input.evaluate((node) => node.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", isComposing: true, bubbles: true })));
  assert.ok(await input.isVisible(), "IME変換のEnterで確定しない");
  await input.press("Enter");
  await title.waitFor();
  assert.equal(await title.textContent(), "四半期報告");
  const download = page.waitForEvent("download");
  await page.getByRole("button", { name: "文書を保存", exact: true }).click();
  assert.equal((await download).suggestedFilename(), "四半期報告.ptica");
  assert.equal(await page.locator(".pg-save-state").textContent(), "書き出し済み");
  assert.equal(
    await page
      .locator('.pg-header [data-command-menu="編集"], .pg-header [data-command-menu="配置"], .pg-header [data-command-menu="表示"]')
      .count(),
    0,
  );
  assert.equal(await page.locator('.pg-dock [data-command-menu="表示"]').count(), 1);
  assert.equal(await page.locator('.pg-toolbar [aria-label="書式のコピー"]').count(), 0);
  await title.click();
  await input.fill("../別の場所");
  await input.press("Enter");
  assert.equal(await input.inputValue(), "../別の場所");
  assert.ok(await page.locator(".pg-title-error").isVisible());
  await page.evaluate(async () => {
    const pg = window.playground;
    const root = document.createElement("div");
    root.className = "ptica-editor";
    root.style.cssText = "position:fixed;inset:0;z-index:1000";
    document.body.append(root);
    pg.dispose();
    const UI = pg.constructor as typeof StandardEditor;
    const ui = new UI(root, {
      deck: pg.canvas.editor.deck,
      title: "ホスト文書",
      files: {
        save: () => {},
        open: () => {},
        exportPptx: () => {},
        rename: async () => {
          throw new Error("同名のファイルがあります");
        },
      },
    });
    ui.setFileState({ dirty: true });
    (window as unknown as { renameUi: typeof ui }).renameUi = ui;
  });
  const host = page.locator(".ptica-editor").last();
  await host.getByRole("button", { name: "文書名を変更" }).click();
  await host.getByRole("textbox", { name: "文書名（拡張子を除く）" }).fill("重複");
  await host.getByRole("textbox", { name: "文書名（拡張子を除く）" }).press("Enter");
  assert.equal(await host.locator(".pg-title-error").textContent(), "同名のファイルがあります");
  assert.equal(await host.getByRole("textbox", { name: "文書名（拡張子を除く）" }).inputValue(), "重複");
  assert.equal(await host.locator(".pg-save-state").textContent(), "未保存");
});

test("ノートはパネル全体に収まり、長文でもスクロールを二重にしない", async ({ page }) => {
  await page.goto(serverURL("playground"));
  await page.getByRole("tab", { name: "ノート", exact: true }).click();
  const panel = page.getByRole("tabpanel", { name: "ノート", exact: true });
  const notes = page.getByRole("textbox", { name: "発表者ノート本文", exact: true });
  const fits = async () => {
    const panelBox = (await panel.boundingBox())!;
    const inputBox = (await notes.boundingBox())!;
    for (const key of ["x", "y", "width", "height"] as const)
      assert.ok(Math.abs(inputBox[key] - panelBox[key]) <= 1, `入力面の${key}がパネルに一致する`);
    const outer = await panel.evaluate((node) => {
      const inspector = node.closest(".pg-inspector")!;
      return {
        panel: node.scrollHeight - node.clientHeight,
        inspector: inspector.scrollHeight - inspector.clientHeight,
        scroll: node.scrollTop,
      };
    });
    assert.ok(outer.panel <= 1 && outer.inspector <= 1, "外側にスクロール領域を作らない");
    assert.equal(outer.scroll, 0);
  };
  await notes.fill("短い発表者ノート");
  await fits();
  assert.equal(await notes.evaluate((node) => node.scrollHeight > node.clientHeight), false, "短いノートはスクロールしない");
  mkdirSync("out", { recursive: true });
  await page.screenshot({ path: "out/ui-notes-short.png" });
  const longNote = Array.from({ length: 200 }, (_, i) => `${i + 1}行目：長い発表者ノートの入力とスクロールを確認します。`).join("\n");
  await notes.fill(longNote);
  for (const [width, height] of [
    [1440, 900],
    [900, 600],
    [420, 480],
  ] as const) {
    await page.setViewportSize({ width, height });
    if (!(await page.getByRole("tab", { name: "ノート", exact: true }).isVisible()))
      await page.getByRole("button", { name: "プロパティの表示切替", exact: true }).click();
    await fits();
    assert.equal(await notes.evaluate((node) => node.scrollHeight > node.clientHeight), true, "長文だけが縦にスクロールする");
    assert.equal(await notes.evaluate((node) => node.scrollWidth > node.clientWidth), false, "長文をパネル内で折り返す");
  }
  await page.setViewportSize({ width: 1440, height: 900 });
  await notes.evaluate((node) => {
    node.scrollTop = 0;
  });
  await notes.hover();
  await page.mouse.wheel(0, 500);
  await page.waitForFunction(() => document.querySelector<HTMLTextAreaElement>(".pg-notes textarea")!.scrollTop > 0);
  await fits();
  await page.screenshot({ path: "out/ui-notes-long.png" });
  await page.evaluate(() => window.playground.canvas.selectSlide(1));
  await notes.fill("2枚目のノート");
  await page.evaluate(() => window.playground.canvas.selectSlide(0));
  assert.equal(await notes.inputValue(), longNote, "スライドごとのノートを保持する");
  await notes.fill("変更後");
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.equal(await notes.inputValue(), longNote, "入力をUndoできる");
  await page.getByRole("tab", { name: "デザイン", exact: true }).click();
  await panel.waitFor({ state: "hidden" });
  await page.getByRole("tab", { name: "ノート", exact: true }).click();
  assert.equal(await notes.inputValue(), longNote);
  await fits();
});

test("文書名の幅・鉛筆・フォーカス離脱での確定", async ({ page }) => {
  await page.goto(serverURL("playground"));
  await page.evaluate(() => document.fonts.ready);
  const title = page.getByRole("button", { name: "文書名を変更", exact: true });
  const input = page.getByRole("textbox", { name: "文書名（拡張子を除く）", exact: true });
  const box = page.locator(".pg-document-title");
  const indicator = page.locator(".pg-title-indicator");
  const original = await box.boundingBox();
  const pencil = await indicator.boundingBox();
  const font = await title.evaluate((node) => {
    const style = getComputedStyle(node);
    return [style.font, style.paddingLeft, style.paddingRight, style.borderLeftWidth];
  });
  await title.click();
  const opened = (await box.boundingBox())!;
  assert.ok(Math.abs(opened.width - original!.width) < 1, "編集開始で幅を変えない");
  assert.equal(opened.height, original!.height, "編集開始で高さを変えない");
  const openedPencil = (await indicator.boundingBox())!;
  assert.ok(Math.abs(openedPencil.x - pencil!.x) < 1 && openedPencil.y === pencil!.y, "鉛筆の位置を変えない");
  assert.deepEqual(
    await input.evaluate((node) => {
      const style = getComputedStyle(node);
      return [style.font, style.paddingLeft, style.paddingRight, style.borderLeftWidth];
    }),
    font,
    "文字の書式と開始位置を揃える",
  );
  await input.fill("日本語とEnglishを含む長い名前を入力して幅を確認する");
  const expanded = (await box.boundingBox())!;
  assert.ok(expanded.width >= opened.width && expanded.width <= 240, "内容に応じて上限まで伸びる");
  await input.fill("短名");
  assert.equal((await box.boundingBox())!.width, expanded.width, "削除しても編集中の幅を縮めない");
  await page.getByRole("tab", { name: "ノート", exact: true }).click();
  await title.waitFor();
  assert.equal(await title.textContent(), "短名");
  assert.equal((await box.boundingBox())!.width, expanded.width, "確定で幅を変えない");
  assert.equal(
    await page.getByRole("tab", { name: "ノート", exact: true }).getAttribute("aria-selected"),
    "true",
    "確定を起こしたクリックも実行する",
  );
  assert.equal(await page.getByRole("tab", { name: "ノート", exact: true }).evaluate((node) => node === document.activeElement), true);
  await title.click();
  await input.fill("Tabで確定");
  await input.press("Tab");
  await title.waitFor();
  assert.equal(await title.textContent(), "Tabで確定");
  assert.equal(await title.evaluate((node) => node === document.activeElement), false, "Tabの移動先から戻さない");
  for (const width of [900, 420]) {
    await page.setViewportSize({ width, height: 800 });
    const normal = (await box.boundingBox())!;
    await title.click();
    assert.ok(Math.abs((await box.boundingBox())!.width - normal.width) < 1, "狭い画面も編集切替で幅を変えない");
    await input.fill("狭い画面でさらに長い名前を入力してもヘッダーがはみ出さない");
    assert.ok((await box.boundingBox())!.width <= 110);
    assert.equal(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth), true);
    await input.press("Escape");
  }
  await page.setViewportSize({ width: 1440, height: 960 });
  await title.click();
  await input.fill("長いファイル名の入力を確認しています");
  await page.screenshot({ path: "out/ui-document-title-editing.png" });
});

test("同名の別文書へクリックで切り替えても前の入力で改名しない", async ({ page }) => {
  await page.goto(serverURL("playground"));
  await page.evaluate(() => {
    const pg = window.playground;
    const root = document.createElement("div");
    root.className = "ptica-editor";
    root.style.cssText = "position:fixed;inset:0;z-index:1000";
    const next = document.createElement("button");
    next.textContent = "別文書に切り替える";
    next.style.cssText = "position:fixed;bottom:0;right:0;z-index:1001";
    next.dataset.renameCalls = "[]";
    document.body.append(root, next);
    pg.dispose();
    let activeDocument = "folder-a/資料.ptica";
    const calls: { document: string; name: string }[] = [];
    const UI = pg.constructor as typeof StandardEditor;
    const ui = new UI(root, {
      deck: pg.canvas.editor.deck,
      title: "資料",
      files: {
        save: () => {},
        open: () => {},
        exportPptx: () => {},
        rename: async (name) => {
          calls.push({ document: activeDocument, name });
          next.dataset.renameCalls = JSON.stringify(calls);
          return name;
        },
      },
    });
    next.onclick = () => {
      activeDocument = "folder-b/資料.ptica";
      ui.replaceDocument(structuredClone(ui.canvas.editor.deck), {});
      ui.setFileState({ title: "資料" });
    };
  });
  const host = page.locator(".ptica-editor").last();
  await host.getByRole("button", { name: "文書名を変更" }).click();
  await host.getByRole("textbox", { name: "文書名（拡張子を除く）" }).fill("旧文書の入力");
  const next = page.getByRole("button", { name: "別文書に切り替える" });
  await next.click();
  await page.evaluate(() => new Promise((resolve) => setTimeout(resolve, 0)));
  assert.equal(await next.getAttribute("data-rename-calls"), "[]");
  assert.equal(await host.getByRole("button", { name: "文書名を変更" }).textContent(), "資料");
  assert.equal(await next.evaluate((node) => document.activeElement === node), true);
});
