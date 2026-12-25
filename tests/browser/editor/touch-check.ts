import assert from "node:assert/strict";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
} from "@ptica/extension-office/model";
import type { Page } from "playwright";
import { expect } from "playwright/test";
import { expandPropertyDetails, panelToggle, settled, takeTool } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ hasTouch: true, isMobile: true, viewport: { width: 800, height: 700 } });

interface Point {
  readonly x: number;
  readonly y: number;
}
const add = ({ x, y }: Point, dx: number, dy: number): Point => ({ x: x + dx, y: y + dy });

/** The fingers on the screen, as the browser gets them from a touch screen. */
async function fingers(page: Page) {
  const cdp = await page.context().newCDPSession(page);
  const send = (type: "touchStart" | "touchMove" | "touchEnd", ...points: Point[]) =>
    cdp.send("Input.dispatchTouchEvent", { type, touchPoints: points.map((point, id) => ({ ...point, id })) });
  /** The fingers stop before they lift: from moving ones Chromium starts a fling, which takes the next press for itself. */
  const up = async () => {
    await page.waitForTimeout(100);
    await send("touchEnd");
    await settled(page);
  };
  return {
    up,
    down: (...points: Point[]) => send("touchStart", ...points),
    move: (...points: Point[]) => send("touchMove", ...points),
    /** Drags with small steps, as a finger does. */
    async drag(from: Point, dx: number, dy: number): Promise<void> {
      await send("touchStart", from);
      for (let i = 1; i <= 10; i++) await send("touchMove", add(from, (dx * i) / 10, (dy * i) / 10));
      await up();
    },
    async tap(point: Point): Promise<void> {
      await send("touchStart", point);
      await send("touchEnd");
      await settled(page);
    },
  };
}
const state = (page: Page) =>
  page.evaluate(() => {
    const { canvas } = window.playground;
    const { selection, mode, view } = canvas.state;
    const { surface } = canvas.view.layout;
    return { selection, mode: mode.kind, zoom: view.zoom, scroll: { x: surface.scrollLeft, y: surface.scrollTop } };
  });
const version = (page: Page) => page.evaluate(() => window.playground.canvas.editor.version);
const frameOf = (page: Page, id: string) =>
  page.evaluate((id) => window.playground.canvas.editor.deck.slides[0]!.elements.find((element) => element.id === id)!.frame, id);
const middle = async (page: Page, selector: string): Promise<Point> => {
  const box = (await page.locator(selector).first().boundingBox())!;
  return { x: box.x + box.width / 2, y: box.y + box.height / 2 };
};
const element = (id: string) => `.pg-canvas .cx-element[data-element-id="${id}"]`;
const menu = (page: Page) => page.getByRole("menu", { name: "スライド編集の操作", exact: true });

test("touch-check", async ({ page }) => {
  await page.goto(serverURL("playground"));
  const deck = createEmptyDeck();
  deck.slides = [
    createSlide("s", [
      createShape("shape", "rect", createFrame(4500000, 2500000, 2500000, 1500000)),
      createTextBox("text", createFrame(1000000, 500000, 3000000, 800000), createTextBody([createParagraph([createTextRun("文字")])])),
    ]),
  ];
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  await panelToggle(page).click();
  const touch = await fingers(page);
  const start = await version(page);

  // One finger moves the view from an empty place and from what is not selected. Nothing is selected on the way.
  await page.evaluate(() => window.playground.canvas.view.setZoom(3));
  const { surface, shape } = { surface: await middle(page, ".pg-stage"), shape: await frameOf(page, "shape") };
  await page.evaluate(() => {
    const { surface } = window.playground.canvas.view.layout;
    surface.scrollTo(surface.scrollWidth / 2 - surface.clientWidth / 2, surface.scrollHeight / 2 - surface.clientHeight / 2);
  });
  const before = await state(page);
  await touch.drag(surface, -80, -60);
  let now = await state(page);
  assert.deepEqual(now.selection, [], "a drag from something that is not selected selects nothing");
  assert.ok(
    Math.abs(now.scroll.x - before.scroll.x - 72) < 10,
    `the view follows the finger: ${JSON.stringify([before.scroll, now.scroll])}`,
  );
  assert.ok(Math.abs(now.scroll.y - before.scroll.y - 54) < 10);
  assert.deepEqual(await frameOf(page, "shape"), shape);

  // A press selects. The next drag moves what is selected, and the view stays.
  await touch.tap(await middle(page, ".pg-stage"));
  now = await state(page);
  assert.deepEqual(now.selection, ["shape"]);
  await touch.drag(await middle(page, ".pg-stage"), 60, 30);
  assert.deepEqual((await state(page)).scroll, now.scroll, "the view stays");
  const moved = await frameOf(page, "shape");
  assert.ok(moved.x > shape.x && moved.y > shape.y, "the selected shape follows the finger");
  assert.equal(await version(page), start + 1, "the drag is one step");

  // A second finger in a drag takes the drag back, without a step of undo.
  const from = await middle(page, ".pg-stage");
  await touch.down(from);
  await touch.move(add(from, 30, 0));
  await touch.move(add(from, 60, 0));
  await touch.down(add(from, 60, 0), add(from, 160, 0));
  await touch.move(add(from, 40, 0), add(from, 180, 0));
  await touch.up();
  assert.deepEqual(await frameOf(page, "shape"), moved);
  assert.equal(await version(page), start + 1);
  assert.ok((await state(page)).zoom > 3, "the two fingers zoom");

  // The areas of the handles are large enough for a finger, and the marks look as they do for a mouse.
  for (const side of ["nw", "e", "s"]) {
    const box = (await page.locator(`[data-handle="shape:${side}"]`).boundingBox())!;
    assert.ok(Math.min(box.width, box.height) > 43.9, `${side}: ${JSON.stringify(box)}`);
    const mark = (await page.locator(`[data-handle="shape:${side}"] .cx-mark`).boundingBox())!;
    assert.ok(Math.abs(mark.width - 10) < 0.1);
  }

  // A press on an empty place selects nothing.
  await page.evaluate(() => window.playground.canvas.view.setZoom("fit"));
  await settled(page);
  const slide = (await page.locator(".pg-canvas").boundingBox())!;
  const empty = { x: slide.x + 30, y: slide.y + slide.height - 30 };
  await touch.tap(empty);
  assert.deepEqual((await state(page)).selection, []);

  // A long press opens the menu of what is under the finger, which then drags nothing, whether it was selected or not.
  for (const selected of [false, true]) {
    await page.evaluate((ids) => window.playground.canvas.select(ids), selected ? ["shape"] : []);
    const at = await middle(page, element("shape"));
    await touch.down(at);
    await menu(page).waitFor();
    assert.deepEqual((await state(page)).selection, ["shape"]);
    for (const step of [10, 40, 80]) await touch.move(add(at, step, step));
    await touch.up();
    await expect(menu(page)).toBeVisible();
    assert.deepEqual(await frameOf(page, "shape"), moved, "the finger that opened the menu moves nothing");
    // The menu works by finger too.
    if (selected) await touch.tap(await middle(page, '.pg-context-menu [role="menuitem"]:has-text("複製")'));
    else await touch.tap(empty);
    await expect(menu(page)).toBeHidden();
  }
  assert.equal(await version(page), start + 2, "the menu duplicated the shape");
  await page.evaluate(() => window.playground.canvas.undo());

  // Two presses edit the text, also in the middle of a low box whose handles are near. Fingers that zoom do not end that, wherever they go down.
  const text = await middle(page, element("text"));
  await touch.tap(text);
  await touch.tap(text);
  const edited = page.locator('.pg-canvas [contenteditable="true"]');
  await expect(edited).toBeVisible();
  for (const [a, b] of [
    [empty, add(empty, 100, 0)],
    [text, add(text, 0, 150)],
    [add(text, 0, 150), text],
  ] as const) {
    const { zoom } = await state(page);
    const apart = (by: number) => [add(a, Math.sign(a.x - b.x) * by, Math.sign(a.y - b.y) * by), b] as const;
    await touch.down(a);
    await touch.down(a, b);
    await touch.move(...apart(20));
    await touch.move(...apart(40));
    await touch.up();
    assert.equal((await state(page)).mode, "text", "the text is still edited");
    assert.ok((await state(page)).zoom > zoom);
    await page.evaluate(() => window.playground.canvas.view.setZoom("fit"));
  }
  await touch.tap(empty);
  await expect(edited).toBeHidden();

  // A finger draws a freeform. Two fingers zoom, and the point that the first one put goes.
  await page.evaluate(() => window.playground.canvas.view.setZoom("fit"));
  await takeTool(page, "図形");
  await page.getByRole("button", { name: "自由曲線を描く", exact: true }).tap();
  await touch.tap(empty);
  await touch.tap(add(empty, 100, -100));
  await touch.down(add(empty, 200, 0));
  await touch.down(add(empty, 200, 0), add(empty, 300, 0));
  await touch.move(add(empty, 200, 0), add(empty, 350, 0));
  await touch.up();
  assert.ok((await state(page)).zoom > 0.5, "two fingers zoom while a freeform is drawn");
  assert.equal(await page.locator(".pg-freeform-preview circle").count(), 3, "two points and the finger");
  await page.getByRole("button", { name: "自由曲線を確定", exact: true }).tap();
  assert.equal((await state(page)).mode, "select");
  await page.evaluate(() => window.playground.canvas.undo());

  // The point between two fingers stays between them.
  await page.evaluate(() => window.playground.canvas.view.setZoom(2));
  await settled(page);
  const center = await middle(page, ".pg-stage");
  const under = (point: Point) =>
    page.locator(".pg-canvas").evaluate((node, { x, y }) => {
      const box = node.getBoundingClientRect();
      return { x: (x - box.x) / box.width, y: (y - box.y) / box.height, width: box.width, height: box.height };
    }, point);
  const held = await under(center);
  await touch.down(add(center, -50, 0));
  await touch.down(add(center, -50, 0), add(center, 50, 0));
  for (let i = 1; i <= 5; i++) await touch.move(add(center, -50 - i * 6, i * 8), add(center, 50 + i * 14, i * 8));
  await settled(page);
  const after = await under(add(center, 20, 40));
  await touch.up();
  const off = { x: (after.x - held.x) * after.width, y: (after.y - held.y) * after.height };
  assert.ok(Math.abs(off.x) < 3 && Math.abs(off.y) < 3, `the view went ${JSON.stringify(off)} px away from the fingers`);
});

test("touch-check: a table", async ({ page }) => {
  await page.goto(serverURL("playground"));
  const deck = createEmptyDeck();
  deck.slides = [createSlide("s", [createTable("table", createFrame(3000000, 2000000, 6000000, 3000000), 3, 3)])];
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  await panelToggle(page).click();
  const touch = await fingers(page);
  const range = () =>
    page.evaluate(() => {
      const { canvas } = window.playground;
      const [table] = canvas.editor.deck.slides[0]!.elements;
      return table?.type === "table" ? canvas.tables.range(table) : undefined;
    });
  await settled(page);
  const box = (await page.locator(element("table")).boundingBox())!;
  const cell = { x: box.width / 3, y: box.height / 3 };
  const at = (x: number, y: number): Point => ({ x: box.x + x, y: box.y + y });
  const covered = { row: 0, column: 0, rowSpan: 1, columnSpan: 1 };

  await touch.tap(at(cell.x * 1.5, cell.y * 1.5));
  assert.deepEqual(await range(), { ...covered, row: 1, column: 1 });
  // Beside the border the finger means the cell, and a drag there moves the border.
  await touch.tap(at(cell.x + 12, cell.y * 2.5));
  assert.deepEqual(await range(), { ...covered, row: 2, column: 1 });
  const start = await version(page);
  await touch.drag(at(cell.x + 12, cell.y * 2.5), 30, 0);
  assert.equal(await version(page), start + 1);
  assert.equal((await range())?.columnSpan, 1, "the drag selects no cells");
  await page.evaluate(() => window.playground.canvas.undo());

  // The band of a column, well above what shows of it.
  await touch.tap(at(cell.x * 2.5, -40));
  assert.deepEqual(await range(), { ...covered, column: 2, rowSpan: 3 });
  // The lower edge moves the table, also a little away from it.
  const before = await frameOf(page, "table");
  await touch.drag(at(cell.x * 0.7, box.height + 30), 40, 20);
  const moved = await frameOf(page, "table");
  assert.ok(moved.x > before.x && moved.y > before.y, "the table follows the finger");
  assert.equal(moved.cx, before.cx);
});

test("touch-check: a tap closes the panel that comes from below and selects what it meets, and a pan leaves it open", async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 700 });
  await page.goto(serverURL("playground"));
  const deck = createEmptyDeck();
  deck.slides = [createSlide("s", [createShape("shape", "rect", createFrame(4500000, 1500000, 2500000, 1500000))])];
  await page.evaluate((deck) => {
    window.playground.replaceDocument(deck, {});
    window.playground.canvas.view.setZoom("fit");
  }, deck);
  const touch = await fingers(page);
  const panel = page.locator(".pg-inspector");
  await touch.tap(await middle(page, ".pg-panel-toggle"));
  await expect(panel).toBeVisible();
  await settled(page);
  const { x, y } = (await page.locator(".pg-stage").boundingBox())!;
  await touch.drag({ x: x + 40, y: y + 40 }, 30, 30);
  await expect(panel).toBeVisible();

  // The edge follows the finger.
  const height = (await panel.boundingBox())!.height;
  await touch.drag(await middle(page, ".pg-panel-edge"), 0, 60);
  assert.ok(Math.abs((await panel.boundingBox())!.height - (height - 60)) < 2);

  await touch.tap(await middle(page, element("shape")));
  await expect(panel).toBeHidden();
  assert.deepEqual((await state(page)).selection, ["shape"]);
});

/** The controls on screen that a finger can miss, or that are outside the window. The handles on the canvas have their own test. */
const missed = (page: Page) =>
  page.evaluate(() => {
    const controls = document.querySelectorAll<HTMLElement>("button, summary, select, input, [role=option], [role=tab], [role=menuitem]");
    return [...controls].flatMap((node) => {
      if (!node.checkVisibility() || node.closest(".cx-slide, .cx-handles, .pg-table-bands, .pg-slide-markers")) return [];
      const { x, right, width, height } = (node.closest("label, .pg-control, .pg-zoom-choice") ?? node).getBoundingClientRect();
      if (width >= 43.9 && height >= 43.9 && x >= 0 && right <= innerWidth) return [];
      return [`${node.ariaLabel ?? node.textContent} ${width}x${height} at ${x}`];
    });
  });

test("touch-check: every control takes a press on 44 px and stays inside a window of 320 px", async ({ page }) => {
  await page.setViewportSize({ width: 320, height: 700 });
  await page.goto(serverURL("playground"));
  const deck = createEmptyDeck();
  deck.slides = [
    createSlide("s", [
      createTextBox("text", createFrame(1000000, 500000, 3000000, 800000), createTextBody([createParagraph([createTextRun("文字")])])),
      createTable("table", createFrame(1000000, 3000000, 6000000, 1500000), 3, 3),
      createShape("shape", "rect", createFrame(8000000, 500000, 2500000, 1500000)),
    ]),
  ];
  await page.evaluate((deck) => {
    window.playground.replaceDocument(deck, {});
    window.playground.canvas.view.setZoom("fit");
  }, deck);
  const at = async (place: string) => {
    await settled(page);
    assert.deepEqual(await missed(page), [], place);
  };
  await at("the editor");
  const touch = await fingers(page);
  const select = (id: string) => page.evaluate((id) => window.playground.canvas.select([id]), id);
  const panel = page.locator(".pg-inspector");
  for (const id of ["text", "table", "shape"]) {
    await select(id);
    await at(`the bubble of ${id}`);
    await touch.tap(await middle(page, ".pg-panel-toggle"));
    await expandPropertyDetails(page);
    await at(`the panel of ${id}`);
    await touch.tap(await middle(page, ".pg-panel-toggle"));
    await expect(panel).toBeHidden();
  }

  // The colors of the theme stand in rows, and the arrow keys follow.
  await touch.tap(await middle(page, '.pg-bubble [aria-label="塗り"]'));
  const color = (name: string) => page.getByRole("radio", { name, exact: true });
  await at("the colors");
  await color("テーマの色 アクセント 1").focus();
  await page.keyboard.press("ArrowDown");
  await expect(color("テーマの色 アクセント 2")).toBeFocused();
  await page.keyboard.press("ArrowRight");
  await expect(color("テーマの色 アクセント 2・明るさ +80%")).toBeFocused();
  await page.keyboard.press("Escape");

  for (const tool of ["図形を挿入", "表を挿入", "グラフを挿入", "そのほか"]) {
    await touch.tap(await middle(page, `.pg-toolbar [aria-label="${tool}"]`));
    await at(tool);
    await page.keyboard.press("Escape");
  }
  await touch.tap(await middle(page, '.pg-header summary[aria-label="そのほか"]'));
  await at("the menu of the header");
  await page.locator(".pg-header-more").getByRole("button", { name: "検索と置換" }).click();
  await page.locator(".pg-find").getByRole("button").first().click();
  await at("the search");
  await page.keyboard.press("Escape");

  // A finger cannot tell the marks of the slides apart. A tap on them opens the list, and leaves the slide.
  await touch.tap(await middle(page, ".pg-slide-markers"));
  await expect(page.locator(".pg-slide-panel")).toBeVisible();
  await at("the slides");
});
