import assert from "node:assert/strict";
import { mkdirSync } from "node:fs";
import { type ChartElement, createChart } from "@ptica/extension-chart";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type ShapeElement,
} from "@ptica/extension-office/model";
import { expandPropertyDetails, panelField, revealProperty, setColorOpacity } from "../../playwright/editor-controls.ts";
import { measurementFonts, serverURL, test } from "../../playwright/fixtures.ts";

test.use({
  viewport: { width: 1280, height: 850 },
  launchOptions: measurementFonts,
});

test("inspector-check", async ({ context }) => {
  const deck = createEmptyDeck();
  const frame = createFrame(444444, 555555, 4567890, 1234567);
  deck.slides.push(
    createSlide("inspector", [createTextBox("text", frame, createTextBody([createParagraph([createTextRun("Inspector preview")])]))]),
  );
  const url = serverURL("playground");

  const page = await context.newPage();
  page.setDefaultTimeout(10000);
  const errors: string[] = [];
  page.on("pageerror", (error) => errors.push(error.message));
  await page.goto(url);
  await page.evaluate((deck) => {
    const pg = window.playground;
    pg.replaceDocument(deck, {});
    pg.canvas.select(["text"]);
  }, deck);
  const state = () => page.evaluate(() => window.playground.canvas.editor.deck.slides[0]!.elements[0] as ShapeElement);
  const settle = () =>
    page.evaluate(() => new Promise<void>((resolve) => requestAnimationFrame(() => requestAnimationFrame(() => resolve()))));
  const scroll = () =>
    page
      .locator(".pg-tab-panel")
      .filter({ has: page.locator(".pg-properties") })
      .evaluate((node) => node.scrollTop);
  assert.equal(await (await panelField(page, "位置X(cm)")).inputValue(), "1.2");
  await (await panelField(page, "位置X(cm)")).fill("2.35");
  await (await panelField(page, "位置X(cm)")).press("Enter");
  await settle();
  assert.deepEqual((await state()).frame, { ...frame, x: 846000 });
  assert.equal(await (await panelField(page, "位置X(cm)")).inputValue(), "2.4");
  // テキストボックスは塗り・線なしで始まる。見出しの＋で追加してから色と線を調べる。
  for (const label of ["塗りを追加", "線を追加"]) {
    await (await panelField(page, label)).click();
    await settle();
  }
  const color = await panelField(page, "塗りの色");
  const rect = await color.boundingBox();
  assert.ok(rect && rect.width === rect.height && rect.width <= 26);
  // biome-ignore lint/performance/useDomNodeTextContent: Playwright's Locator.innerText, which reads the text as rendered.
  assert.match(await color.locator("..").locator(".pg-color-code").innerText(), /^#[0-9A-F]{6}$/);
  await color.click();
  await page.getByRole("button", { name: "テーマ色 アクセント 2", exact: true }).click();
  await page.keyboard.press("Escape");
  await settle();
  await setColorOpacity(page, "塗りの色", "51");
  await settle();
  // biome-ignore lint/performance/useDomNodeTextContent: Playwright's Locator.innerText, which reads the text as rendered.
  assert.match(await (await panelField(page, "塗りの色")).locator("..").locator(".pg-color-code").innerText(), /^#[0-9A-F]{6} 51%$/);
  let el = await state();
  assert.ok(el.fill.kind === "solid");
  assert.equal(el.fill.color.alpha, 51000);
  // 線種・矢印・段落の間隔は詳細設定に入っている。
  await expandPropertyDetails(page);
  await page.locator(".pg-inspector").getByRole("combobox", { name: "線の種類", exact: true }).click();
  const option = page.getByRole("option", { name: "破線", exact: true });
  assert.equal(await option.locator("svg path[stroke-dasharray]").count(), 1);
  await option.click();
  await settle();
  el = await state();
  assert.ok(el.line.kind === "solid");
  assert.equal(el.line.dash, "dash");
  const start = page.getByRole("combobox", { name: "始点の矢印", exact: true });
  await start.focus();
  await start.press("ArrowDown");
  assert.equal(await page.getByRole("option", { name: "三角", exact: true }).locator("[transform]").count(), 1);
  await page.keyboard.press("ArrowDown");
  await page.keyboard.press("Enter");
  await settle();
  el = await state();
  assert.ok(el.line.kind === "solid");
  assert.equal(el.line.headEnd.type, "triangle");
  await page.getByRole("combobox", { name: "始点の矢印の大きさ", exact: true }).click();
  await page.getByRole("option", { name: "幅大・長さ小", exact: true }).click();
  await settle();
  el = await state();
  assert.ok(el.line.kind === "solid");
  assert.deepEqual(el.line.headEnd, { type: "triangle", width: "lg", length: "sm" });
  const end = page.getByRole("combobox", { name: "終点の矢印", exact: true });
  await end.click();
  assert.equal(await page.getByRole("option", { name: "三角", exact: true }).locator("[transform]").count(), 0);
  await page.keyboard.press("Escape");
  assert.equal(await end.getAttribute("aria-expanded"), "false");
  const font = await panelField(page, "日本語フォント");
  await font.scrollIntoViewIfNeeded();
  const fit = await font.evaluate((node) => {
    const panel = node.closest(".pg-tab-panel")!.getBoundingClientRect(),
      rect = node.getBoundingClientRect();
    return { left: rect.left >= panel.left, right: rect.right <= panel.right, width: rect.width };
  });
  assert.ok(fit.left && fit.right && fit.width > 180, JSON.stringify(fit));
  // 下部の入力による再描画と、Undoによる再描画の両方で現在の表示位置を保つ。
  // テキストのタブの詳細をすべて開き、パネルをスクロールが必要な長さにする。
  await expandPropertyDetails(page, "テキスト");
  const spacing = await panelField(page, "段落前の間隔");
  await spacing.scrollIntoViewIfNeeded();
  await spacing.focus();
  const before = await scroll();
  assert.ok(before > 100, `スクロール位置: ${before}`);
  await spacing.fill("6");
  await spacing.press("Enter");
  await settle();
  assert.ok(Math.abs((await scroll()) - before) <= 1, `入力でスクロール移動: ${before} → ${await scroll()}`);
  await page.evaluate(() => window.playground.canvas.editor.undo());
  await settle();
  assert.ok(Math.abs((await scroll()) - before) <= 1, "Undoでスクロール位置が変わりました");
  assert.deepEqual(errors, []);
  mkdirSync("out", { recursive: true });
  await revealProperty(page.locator(".pg-inspector").getByRole("combobox", { name: "線の種類", exact: true, includeHidden: true }));
  await page.locator(".pg-inspector").getByRole("combobox", { name: "線の種類", exact: true }).scrollIntoViewIfNeeded();
  await page.locator(".pg-inspector").getByRole("combobox", { name: "線の種類", exact: true }).click();
  await page.screenshot({ path: "out/inspector-light.png" });
  await page.keyboard.press("Escape");
  await page
    .locator(".ptica-editor")
    .first()
    .evaluate((node) => {
      const root = node as HTMLElement;
      for (const [key, value] of Object.entries({
        "--vscode-editor-background": "#1e1e1e",
        "--vscode-sideBar-background": "#252526",
        "--vscode-input-background": "#313135",
        "--vscode-foreground": "#dddddd",
        "--vscode-descriptionForeground": "#aaaaaa",
        "--vscode-panel-border": "#434343",
      }))
        root.style.setProperty(key, value);
    });
  await revealProperty(font);
  await font.scrollIntoViewIfNeeded();
  await page.screenshot({ path: "out/inspector-dark.png" });
  console.log(
    "プロパティパネル: 小数表示と精度保持、色・数値操作、線と矢印の候補・キーボード、フォントの幅、編集・Undoのスクロール保持: OK",
  );
});

// Chromium dispatches the toggle event of a details after the next frame. A redraw that comes before it, from another
// selection or from a field change, keeps the details that the user opened.
test("keeps the details that the user opened when the panel redraws before the next frame", async ({ context }) => {
  const deck = createEmptyDeck();
  const body = () => createTextBody([createParagraph([createTextRun("Details")])]);
  deck.slides.push(
    createSlide("details", [
      createTextBox("a", createFrame(444444, 555555, 4567890, 1234567), body()),
      createTextBox("b", createFrame(444444, 2555555, 4567890, 1234567), body()),
    ]),
  );
  const page = await context.newPage();
  page.setDefaultTimeout(10000);
  await page.goto(serverURL("playground"));
  await page.evaluate((deck) => {
    window.playground.replaceDocument(deck, {});
    window.playground.canvas.select(["a"]);
  }, deck);
  const details = page.locator('.pg-properties details.pg-details[data-details="文字の詳細"]');
  const isOpen = () => details.evaluate((node) => (node as HTMLDetailsElement).open);
  for (const redraw of ["select", "field-change"] as const) {
    await page.evaluate(() => new Promise<void>((resolve) => requestAnimationFrame(() => requestAnimationFrame(() => resolve()))));
    assert.equal(await isOpen(), false, redraw);
    await details.locator("summary").click();
    await page.evaluate((redraw) => {
      if (redraw === "select") {
        window.playground.canvas.select(["b"]);
        return;
      }
      const bold = document.querySelector<HTMLInputElement>('.pg-properties [aria-label="太字"]')!;
      bold.checked = !bold.checked;
      bold.dispatchEvent(new Event("change", { bubbles: true }));
    }, redraw);
    await page.evaluate(() => new Promise<void>((resolve) => requestAnimationFrame(() => requestAnimationFrame(() => resolve()))));
    assert.equal(await isOpen(), true, redraw);
    await details.locator("summary").click();
  }
});

// Two series of a chart share a name, so their fields and details have the same wording. Changing a field of the
// second series from the keyboard keeps the focus on that field, and only its details open, after the panel redraws.
test("returns the focus and the open details to the field that changed when two fields share a name", async ({ context }) => {
  const deck = createEmptyDeck();
  const color = { kind: "theme", value: "accent1" } as const;
  deck.slides.push(
    createSlide("chart", [
      createChart("c", createFrame(444444, 555555, 6000000, 4000000), {
        kind: "bar",
        title: "",
        categories: ["A"],
        series: [
          { name: "売上", values: [1], color },
          { name: "売上", values: [2], color },
        ],
      }),
    ]),
  );
  const page = await context.newPage();
  page.setDefaultTimeout(10000);
  const errors: string[] = [];
  page.on("pageerror", (error) => errors.push(error.message));
  await page.goto(serverURL("playground"));
  await page.evaluate((deck) => {
    window.playground.replaceDocument(deck, {});
    window.playground.canvas.select(["c"]);
  }, deck);
  const settle = () =>
    page.evaluate(() => new Promise<void>((resolve) => requestAnimationFrame(() => requestAnimationFrame(() => resolve()))));
  const series = page.locator(".pg-properties details.pg-details").filter({ has: page.locator("summary", { hasText: /^売上の設定$/ }) });
  const secondary = () => series.nth(1).getByRole("checkbox", { name: "売上を第2軸に表示", exact: true });
  const opened = () => series.evaluateAll((nodes) => nodes.map((node) => (node as HTMLDetailsElement).open));
  const axes = () =>
    page.evaluate(() =>
      (window.playground.canvas.editor.deck.slides[0]!.elements[0] as ChartElement).data.series.map((s) => !!s.secondaryAxis),
    );
  await settle();
  assert.deepEqual(await opened(), [false, false]);
  await series.nth(1).locator("summary").click();
  await secondary().focus();
  await page.keyboard.press("Space");
  await settle();
  assert.deepEqual(await axes(), [false, true]);
  assert.deepEqual(await opened(), [false, true], "only the details of the second series stay open");
  assert.equal(await secondary().evaluate((node) => node === document.activeElement), true, "the focus returns to the second series");
  // The next key press goes to the same field, not to the first series that has the same name.
  await page.keyboard.press("Space");
  await settle();
  assert.deepEqual(await axes(), [false, false]);
  assert.equal(await secondary().evaluate((node) => node === document.activeElement), true);
  assert.deepEqual(errors, []);
});
