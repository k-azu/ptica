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
import {
  expandPropertyDetails,
  openColor,
  openSection,
  panelField,
  revealProperty,
  setColorOpacity,
} from "../../playwright/editor-controls.ts";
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
  // A text box starts without a fill and a line. A color gives it each.
  const shownColor = async (label: string) =>
    (await panelField(page, label)).evaluate((node) => node.parentElement!.querySelector(".pg-color-name")!.textContent);
  assert.equal(await shownColor("塗りの色"), "なし");
  for (const label of ["塗りの色", "線の色"]) {
    await (await openColor(page, label)).getByRole("radio", { name: "テーマの色 アクセント 2", exact: true }).click();
    await page.keyboard.press("Escape");
    await settle();
    assert.match(await shownColor(label), /^(アクセント 2|#[0-9A-F]{6})$/);
  }
  await setColorOpacity(page, "塗りの色", "51");
  assert.match(await shownColor("塗りの色"), / 51%$/);
  let el = await state();
  assert.ok(el.fill.kind === "solid");
  assert.equal(el.fill.color.alpha, 51000);
  await expandPropertyDetails(page);
  /** Opens the list of a field, as a person does with a press on it. */
  const openList = async (label: string) => {
    await (await panelField(page, label)).click();
    return page.locator(".pg-list-popover");
  };
  const option = (await openList("線の種類")).getByRole("option", { name: "破線", exact: true });
  assert.equal(await option.locator("svg path[stroke-dasharray]").count(), 1);
  await option.click();
  await settle();
  el = await state();
  assert.ok(el.line.kind === "solid");
  assert.equal(el.line.dash, "dash");
  assert.equal(await page.locator(".pg-list-popover").count(), 0, "a choice closes the list of the panel");
  assert.equal(await page.evaluate(() => document.activeElement?.getAttribute("aria-label")), "線の種類");

  // The keyboard opens a list, moves in it, finds an item by its first letters and closes it.
  const active = () =>
    page.evaluate(() => {
      const list = document.querySelector(".pg-list-popover [role=listbox]");
      return document.getElementById(list?.getAttribute("aria-activedescendant") ?? "")?.textContent;
    });
  const dash = await panelField(page, "線の種類");
  await dash.focus();
  await page.keyboard.press("ArrowDown");
  assert.equal(await active(), "破線", "the list starts at the value that holds");
  await page.keyboard.press("ArrowDown");
  assert.equal(await active(), "長い破線");
  await page.keyboard.press("Escape");
  await settle();
  assert.equal(await page.locator(".pg-list-popover").count(), 0);
  assert.equal(((await state()).line as { dash: string }).dash, "dash", "Escape keeps the value");
  await page.keyboard.press("ArrowDown");
  await page.keyboard.press("End");
  await page.keyboard.press("Enter");
  await settle();
  assert.equal(((await state()).line as { dash: string }).dash, "dashDot");
  // A long choice takes a line of its own, so that it and the width beside it can be read.
  const cut = await dash.evaluate((node) => {
    const shown = node.clientWidth;
    node.style.flex = "none";
    const whole = node.clientWidth;
    node.style.flex = "";
    return shown < whole;
  });
  assert.equal(cut, false);
  assert.equal(await (await panelField(page, "線の太さ(pt)")).evaluate((node) => node.scrollWidth > node.clientWidth), false);

  const font = await panelField(page, "フォント");
  await font.scrollIntoViewIfNeeded();
  const fit = await font.evaluate((node) => {
    const panel = node.closest(".pg-tab-panel")!.getBoundingClientRect(),
      rect = node.getBoundingClientRect();
    return { left: rect.left >= panel.left, right: rect.right <= panel.right, width: rect.width };
  });
  assert.ok(fit.left && fit.right && fit.width > 150, JSON.stringify(fit));
  // A redraw after a change far down, and one after an undo, keep the place that is shown.
  const inset = await panelField(page, "縦の余白(cm)");
  await inset.scrollIntoViewIfNeeded();
  await inset.focus();
  const before = await scroll();
  assert.ok(before > 100, `scrolled to ${before}`);
  await inset.fill("0.2");
  await inset.press("Enter");
  await settle();
  assert.ok(Math.abs((await scroll()) - before) <= 1, `a change scrolls the panel: ${before} to ${await scroll()}`);
  await page.evaluate(() => window.playground.canvas.editor.undo());
  await settle();
  assert.ok(Math.abs((await scroll()) - before) <= 1, "an undo scrolls the panel");

  // The slide follows the name of a number while it is dragged. One undo takes the drag back, and Escape leaves no trace.
  await page.evaluate(() => window.playground.canvas.select(["text"]));
  await settle();
  const size = async () => (await state()).frame.cx;
  const start = await size();
  const name = (await panelField(page, "横幅(cm)"))
    .locator("xpath=ancestor::*[contains(@class,'pg-number')][1]")
    .locator(".pg-field-prefix");
  await name.scrollIntoViewIfNeeded();
  const box = (await name.boundingBox())!;
  const drag = async (dx: number) => {
    await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2);
    await page.mouse.down();
    await page.mouse.move(box.x + box.width / 2 + dx, box.y + box.height / 2, { steps: 5 });
    await settle();
  };
  await drag(30);
  const during = await size();
  assert.ok(during > start, "the slide follows");
  await page.mouse.up();
  await settle();
  assert.equal(await size(), during);
  await page.evaluate(() => window.playground.canvas.undo());
  await settle();
  assert.equal(await size(), start);
  await drag(30);
  assert.ok((await size()) > start);
  await page.keyboard.press("Escape");
  await page.mouse.up();
  await settle();
  assert.equal(await size(), start);

  // Shift takes larger steps, and a number outside the range tells the range and keeps the document.
  const rotation = await panelField(page, "回転(度)");
  await rotation.focus();
  await page.keyboard.press("ArrowUp");
  await page.keyboard.press("Shift+ArrowUp");
  await page.keyboard.press("Tab");
  await settle();
  assert.equal((await state()).frame.rot, 11 * 60000);
  await (await panelField(page, "回転(度)")).fill("999");
  await page.keyboard.press("Tab");
  await settle();
  assert.equal(await page.locator(".pg-properties .pg-field-problem").textContent(), "-360〜360° の範囲で入力してください");
  assert.equal((await state()).frame.rot, 11 * 60000);
  await (await panelField(page, "回転(度)")).focus();
  await page.keyboard.press("Escape");
  assert.equal(await (await panelField(page, "回転(度)")).inputValue(), "11");
  assert.equal(await page.locator(".pg-properties .pg-field-problem").count(), 0);
  assert.deepEqual(errors, []);
  mkdirSync("out", { recursive: true });
  await (await panelField(page, "線の種類")).scrollIntoViewIfNeeded();
  await openList("線の種類");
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
  const series = page.locator(".pg-properties details.pg-details").filter({ has: page.locator("summary", { hasText: /^売上$/ }) });
  const secondary = () => series.nth(1).getByRole("checkbox", { name: "売上を第2軸で見る", exact: true });
  const opened = () => series.evaluateAll((nodes) => nodes.map((node) => (node as HTMLDetailsElement).open));
  const axes = () =>
    page.evaluate(() =>
      (window.playground.canvas.editor.deck.slides[0]!.elements[0] as ChartElement).data.series.map((s) => !!s.secondaryAxis),
    );
  await settle();
  await openSection(page, "chart-series");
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
