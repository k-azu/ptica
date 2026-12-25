import {
  type createDeck,
  createEmptyDeck,
  createFrame,
  createGroup,
  createImage,
  createLine,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  points,
} from "@ptica/extension-office/model";
import type { Page } from "playwright";
import { expect } from "playwright/test";
import { serverURL, test } from "../../playwright/fixtures.ts";

// The slide fills the canvas from the top to the toolbar.
test.use({ viewport: { width: 1280, height: 600 } });

const at = (x: number, y: number, w: number, h: number) => createFrame(points(x), points(y), points(w), points(h));
const text = (value: string) => createTextBody([createParagraph([createTextRun(value)])]);
const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";

async function open(page: Page, elements: Parameters<typeof createSlide>[1]): Promise<void> {
  const problems: string[] = [];
  page.on("pageerror", (error) => problems.push(error.message));
  await page.goto(serverURL("playground").replace("?zoom=actual", ""));
  const deck: ReturnType<typeof createDeck> = createEmptyDeck();
  deck.assets = [{ id: "photo", kind: "image", uri: "asset:photo", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 }];
  deck.slides = [createSlide("s", elements)];
  await page.evaluate(
    ({ deck, png }) => window.playground.replaceDocument(deck, { photo: Uint8Array.from(atob(png), (c) => c.charCodeAt(0)) }),
    { deck, png: PNG },
  );
  expect(problems).toEqual([]);
}
/** The place of the bubble waits for a frame, and so does a popover that shows a new value. */
const frames = (page: Page) =>
  page.evaluate(() => new Promise<void>((resolve) => requestAnimationFrame(() => requestAnimationFrame(() => resolve()))));
async function select(page: Page, ...ids: string[]): Promise<void> {
  await page.evaluate((ids) => window.playground.canvas.select(ids), ids);
  await frames(page);
}
const control = (page: Page, name: string) => page.locator(`.pg-bubble button[aria-label="${name}"]`);
const popover = (page: Page) => page.locator(".pg-bubble-popover");
const swatch = (page: Page, name: string) => page.locator(".pg-color-picker").getByRole("radio", { name, exact: true });
const focused = (page: Page) =>
  page.evaluate(() => document.activeElement?.getAttribute("aria-label") ?? document.activeElement?.textContent ?? "");
const element = (page: Page, id: string) =>
  page.evaluate((id) => window.playground.canvas.editor.deck.slides[0]!.elements.find((el) => el.id === id)!, id);

/**
 * Where the bubble is, how far from what the selection shows, and what it covers of the frame, of the text and the caret,
 * of the handles and of other parts.
 */
const measure = (page: Page) =>
  page.evaluate(() => {
    const rect = (node: Element) => node.getBoundingClientRect();
    const bubble = document.querySelector<HTMLElement>(".pg-bubble")!;
    if (bubble.hidden) return undefined;
    const { canvas } = window.playground;
    const box = rect(bubble),
      { frame: bare, shown: frame, handles, rotateHandle } = canvas.view.selectionRects()!;
    const range = document.createRange();
    const texts = canvas.state.selection.flatMap((id) => {
      const nodes = document.createTreeWalker(
        document.querySelector(`.pg-canvas .cx-element[data-element-id="${id}"]`)!,
        NodeFilter.SHOW_TEXT,
      );
      const rects: DOMRect[] = [];
      while (nodes.nextNode()) {
        range.selectNodeContents(nodes.currentNode);
        rects.push(...range.getClientRects());
      }
      return rects.filter(({ height }) => height > 0);
    });
    const covers = (other: { left: number; top: number; right: number; bottom: number }) =>
      box.left < other.right && other.left < box.right && box.top < other.bottom && other.top < box.bottom;
    const parts = [...document.querySelectorAll(".pg-toolbar, .pg-find, .pg-notice")].filter((node) => rect(node).width > 0);
    return {
      left: box.left,
      top: box.top,
      side: box.top >= frame.bottom ? "below" : box.bottom <= frame.top ? "above" : "over",
      gap: Math.round(Math.max(box.top - frame.bottom, frame.top - box.bottom)),
      covered: [bare, ...texts, ...handles, ...(rotateHandle ? [rotateHandle] : []), ...parts.map(rect)].filter(covers).length,
      runsOut: {
        top: texts.some(({ top }) => top < bare.top - 20),
        bottom: texts.some(({ bottom }) => bottom > bare.bottom + 20),
        left: texts.some(({ left }) => left < bare.left - 20),
        right: texts.some(({ right }) => right > bare.right + 20),
      },
      onCanvas: ((area) => box.left >= area.left && box.right <= area.right && box.top >= area.top)(
        rect(document.querySelector(".pg-stage")!),
      ),
    };
  });

const ELEMENTS = () => [
  createShape("huge", "rect", at(40, 40, 880, 460)),
  createShape("shape", "rect", at(380, 160, 180, 90), { text: text("重点施策") }),
  createShape("low", "rect", at(380, 440, 180, 90), { text: text("下") }),
  createShape("turned", "rect", { ...at(60, 160, 120, 90), rot: 180 * 60000 }),
  createTextBox("text", at(620, 60, 300, 40), text("継続率")),
  createImage("image", "photo", at(60, 300, 120, 80)),
  createTable("table", at(620, 200, 280, 90), 3, 3),
  createTable("high", at(240, 4, 120, 40), 1, 1),
  createLine("line", { x: points(620), y: points(400) }, { x: points(900), y: points(420) }),
];

// The bubble is at the selection, and covers neither it nor its handles.
test("bubble-check", async ({ page }) => {
  await open(page, ELEMENTS());
  const places: Record<string, unknown> = {};
  for (const id of ["shape", "low", "turned", "text", "image", "table", "high", "line"]) {
    await select(page, id);
    const { side, gap, covered, onCanvas } = (await measure(page))!;
    places[id] = { side, gap, covered, onCanvas };
  }
  const near = { gap: 12, covered: 0, onCanvas: true };
  expect(places).toEqual({
    shape: { side: "below", ...near },
    // The toolbar leaves no room below, so the bubble goes past the rotate handle.
    low: { side: "above", ...near, gap: 36 },
    turned: { side: "above", ...near },
    text: { side: "below", ...near },
    image: { side: "below", ...near },
    table: { side: "above", ...near },
    high: { side: "below", ...near },
    line: { side: "above", ...near },
  });

  // Text that is edited and an image that is cropped keep the side.
  await page.evaluate(() => window.playground.canvas.startEditing("shape"));
  await frames(page);
  expect(await measure(page)).toMatchObject({ side: "below", covered: 0 });
  await page.evaluate(() => {
    window.playground.canvas.exitMode("text");
    window.playground.canvas.startCropping("image");
  });
  await frames(page);
  expect(await measure(page)).toMatchObject({ side: "below", covered: 0 });
  await control(page, "完了").click();
  expect(await page.evaluate(() => window.playground.canvas.state.mode.kind)).toBe("select");

  // It is away while the person types in the search box, and beside the box once the person goes back to the slide.
  await select(page, "text");
  await page.locator(".pg-canvas").focus();
  await page.keyboard.press("Control+f");
  await expect(page.locator(".pg-bubble")).toBeHidden();
  await page.locator(".pg-canvas").focus();
  await expect(page.locator(".pg-bubble")).toBeVisible();
  await frames(page);
  expect(await measure(page)).toMatchObject({ covered: 0 });
  await page.keyboard.press("Escape");
  await expect(page.locator(".pg-find")).toBeHidden();

  // Selected things that are larger than the window leave room only at the top.
  await select(page, "huge");
  await page.evaluate(() => {
    const { view } = window.playground.canvas;
    view.setZoom(2);
    view.layout.surface.scrollTop = 300;
  });
  await frames(page);
  expect(await measure(page)).toMatchObject({ side: "over", onCanvas: true });
});

test("the bubble stays under the pointer while the format changes, and keeps its distance while text is typed", async ({ page }) => {
  await open(page, [
    createTextBox("text", at(300, 200, 260, 40), {
      ...text("既存顧客の継続率を引き上げる"),
      autofit: { kind: "resizeShape" },
    }),
  ]);
  await select(page, "text");
  const before = (await measure(page))!;
  await control(page, "太字").click();
  await control(page, "大きさ").click();
  await popover(page).getByRole("option", { name: "20 pt", exact: true }).click();
  await frames(page);
  const after = (await measure(page))!;
  expect([after.left, after.top]).toEqual([before.left, before.top]);
  // A much larger font makes the box reach the bubble, which goes on once the person is done with it.
  await popover(page).getByRole("option", { name: "72 pt", exact: true }).click();
  await frames(page);
  expect((await measure(page))!.top).toBe(before.top);
  await page.keyboard.press("Escape");
  await page.keyboard.press("Escape");
  await page.mouse.move(5, 5);
  await expect.poll(async () => (await measure(page))!.covered).toBe(0);

  await open(page, [createTextBox("text", at(300, 200, 260, 40), { ...text("継続"), autofit: { kind: "resizeShape" } })]);
  await page.evaluate(() => {
    window.playground.canvas.startEditing("text");
    window.playground.canvas.text.setSelection(2, 2);
  });
  await frames(page);
  const typing = (await measure(page))!;
  for (let i = 0; i < 4; i++) await page.keyboard.press("Enter");
  await frames(page);
  const typed = (await measure(page))!;
  expect(typed.top).toBeGreaterThan(typing.top + 50);
  expect(typed).toMatchObject({ side: "below", gap: 12 });
  // The box reaches the toolbar, so the bubble goes above, and stays there when there is room again.
  for (let i = 0; i < 9; i++) await page.keyboard.press("Enter");
  await frames(page);
  expect(await measure(page)).toMatchObject({ side: "above", covered: 0 });
  for (let i = 0; i < 9; i++) await page.keyboard.press("Backspace");
  await frames(page);
  expect(await measure(page)).toMatchObject({ side: "above", covered: 0 });
});

const NOWHERE = { top: false, bottom: false, left: false, right: false };
const LONG = "継続率を上げる施策を、部門ごとに担当と期限を決めて進める。";

// The person sees all of what they write, also where it runs out of the frame.
test("the bubble stays clear of the text that runs out of the frame", async ({ page }) => {
  const body = (value: string, props: Partial<ReturnType<typeof text>> = {}) => ({ text: { ...text(value), ...props } });
  const narrow = (y: number) => at(400, y, 150, 40);
  await open(page, [
    createShape("below", "rect", narrow(120), body(LONG, { anchor: "top" })),
    createShape("above", "rect", narrow(330), body(LONG, { anchor: "bottom" })),
    createShape("both", "rect", narrow(220), body(LONG, { anchor: "middle" })),
    createShape("sides", "rect", at(400, 220, 60, 40), body(LONG.slice(0, 14), { wrap: false })),
    createShape("quarter", "rect", { ...narrow(222), rot: 90 * 60000 }, body(LONG, { anchor: "top" })),
    createShape("over", "rect", { ...narrow(260), rot: 180 * 60000 }, body(LONG, { anchor: "top" })),
    createShape("low", "rect", narrow(480), body(LONG, { anchor: "bottom" })),
    createGroup("group", [createShape("inner", "rect", narrow(120), body(LONG, { anchor: "top" }))]),
    createShape("empty", "rect", at(700, 120, 60, 8), { text: createTextBody([createParagraph([])]) }),
  ]);
  const places: Record<string, unknown> = {};
  for (const id of ["below", "above", "both", "sides", "quarter", "over", "low"]) {
    await select(page, id);
    const chosen = (await measure(page))!;
    await page.evaluate((id) => window.playground.canvas.startEditing(id), id);
    await frames(page);
    const { side, gap, covered, runsOut } = (await measure(page))!;
    places[id] = { side, gap, covered, runsOut: Object.entries(runsOut).flatMap(([edge, out]) => (out ? edge : [])) };
    // The bubble is there already when the person begins to write in what they selected.
    expect(chosen, id).toMatchObject({ side, gap, covered });
    await page.evaluate(() => window.playground.canvas.exitMode("text"));
  }
  await select(page, "group");
  expect(await measure(page)).toMatchObject({ side: "below", gap: 12, covered: 0, runsOut: { bottom: true } });
  const near = { gap: 12, covered: 0 };
  expect(places).toEqual({
    below: { side: "below", ...near, runsOut: ["bottom"] },
    above: { side: "below", ...near, runsOut: ["top"] },
    both: { side: "below", ...near, runsOut: ["top", "bottom"] },
    sides: { side: "below", ...near, runsOut: ["right"] },
    quarter: { side: "below", ...near, runsOut: ["left"] },
    over: { side: "above", ...near, runsOut: ["top"] },
    low: { side: "above", ...near, runsOut: ["top"] },
  });

  // The empty line of a shape without text shows nothing until the person writes there.
  await select(page, "empty");
  const { frame, shown } = await page.evaluate(() => {
    const { frame, shown } = window.playground.canvas.view.selectionRects()!;
    return { frame: frame.toJSON(), shown: shown.toJSON() };
  });
  expect(shown).toEqual(frame);
  await page.evaluate(() => window.playground.canvas.startEditing("empty"));
  await frames(page);
  expect(await measure(page)).toMatchObject({ side: "below", gap: 12, covered: 0 });
});

test("the bubble keeps its distance from text that grows out of the frame, composed text too", async ({ page, context }) => {
  await open(page, [
    createShape("shape", "rect", at(400, 160, 150, 40), { text: { ...text("継続"), anchor: "top" } }),
    createTable("table", at(620, 100, 200, 40), 1, 2),
  ]);
  const cdp = await context.newCDPSession(page);
  const compose = (value: string) =>
    cdp.send("Input.imeSetComposition", { text: value, selectionStart: value.length, selectionEnd: value.length });
  await page.evaluate(() => {
    window.playground.canvas.startEditing("shape");
    window.playground.canvas.text.setSelection(2, 2);
  });
  await frames(page);
  expect(await measure(page)).toMatchObject({ side: "below", gap: 12, covered: 0, runsOut: NOWHERE });
  const start = (await measure(page))!;
  // The text grows with each step of the composition, of which the document has nothing yet.
  for (const length of [2, 9, 22]) {
    await compose("ぶもんごとにたんとうときげんをきめてすすめる".slice(0, length));
    await frames(page);
    expect(await measure(page), `${length} characters`).toMatchObject({ side: "below", gap: 12, covered: 0 });
  }
  const composed = (await measure(page))!;
  expect(composed).toMatchObject({ side: "below", gap: 12, covered: 0, runsOut: { bottom: true } });
  expect(composed.top).toBeGreaterThan(start.top + 20);
  await cdp.send("Input.insertText", { text: "部門" });
  await frames(page);
  expect(await measure(page)).toMatchObject({ side: "below", gap: 12, covered: 0 });

  // Once the text reaches the toolbar the bubble goes above, and stays there until something else is selected.
  let side: string | undefined = "below";
  for (let i = 0; i < 16; i++) {
    await page.keyboard.press("Enter");
    await frames(page);
    const place = (await measure(page))!;
    expect(place, `line ${i}`).toMatchObject({ covered: 0, onCanvas: true });
    if (side === "above") expect(place.side).toBe("above");
    side = place.side;
  }
  expect(side).toBe("above");
  for (let i = 0; i < 14; i++) await page.keyboard.press("Backspace");
  await frames(page);
  expect(await measure(page)).toMatchObject({ side: "above", covered: 0 });
  await page.evaluate(() => window.playground.canvas.exitMode("text"));
  await select(page);
  await select(page, "shape");
  expect(await measure(page)).toMatchObject({ side: "below", gap: 12, covered: 0 });

  // A cell.
  await page.evaluate(() => {
    const { canvas } = window.playground;
    const table = canvas.editor.deck.slides[0]!.elements.find(({ id }) => id === "table")!;
    canvas.startEditing("table", { cellId: (table as unknown as { cells: { id: string }[] }).cells[0]!.id });
  });
  await frames(page);
  await compose("ぶもんごとにたんとうときげんをきめてすすめる");
  await frames(page);
  expect(await measure(page)).toMatchObject({ covered: 0 });
  await cdp.send("Input.insertText", { text: LONG });
  for (let i = 0; i < 3; i++) await page.keyboard.press("Enter");
  await frames(page);
  expect(await measure(page)).toMatchObject({ covered: 0 });
});

test("the bubble stays above the text being edited when the slide scrolls", async ({ page }) => {
  await open(page, [createShape("shape", "rect", at(200, 200, 150, 40), { text: { ...text("継続"), anchor: "top" } })]);
  await page.evaluate(() => window.playground.canvas.view.setZoom(1.5));
  await select(page, "shape");
  expect(await measure(page)).toMatchObject({ side: "below", gap: 12, covered: 0 });
  await page.evaluate(() => {
    window.playground.canvas.startEditing("shape");
    window.playground.canvas.text.setSelection(2, 2);
  });
  const lines = 9;
  for (let i = 0; i < lines; i++) await page.keyboard.press("Enter");
  await frames(page);
  expect(await measure(page)).toMatchObject({ side: "above", covered: 0, onCanvas: true });
  for (let i = 0; i < lines; i++) await page.keyboard.press("Backspace");
  const scrollTop = () => page.evaluate(() => window.playground.canvas.view.layout.surface.scrollTop);
  const before = await scrollTop();
  await page.mouse.move(700, 400);
  await page.mouse.wheel(0, 20);
  await expect.poll(scrollTop).toBe(before + 20);
  await frames(page);
  expect(await measure(page)).toMatchObject({ side: "above", covered: 0 });
});

test("a popover stays open with the focus while its values change", async ({ page }) => {
  await open(page, ELEMENTS());
  await select(page, "shape");
  await control(page, "線").click();
  // The shape has no line. A color gives it one, and with it a width.
  await popover(page).getByLabel("線の色", { exact: true }).click();
  await swatch(page, "テーマの色 アクセント 1").click();
  await page.keyboard.press("Escape");
  await frames(page);
  const width = popover(page).getByLabel("線の太さ(pt)", { exact: true });
  await width.fill("3");
  await width.press("Enter");
  await frames(page);
  expect(await element(page, "shape")).toMatchObject({ line: { kind: "solid", width: 38100 } });
  expect(await focused(page)).toBe("線の太さ(pt)");

  // The color picker stays open too, for another try, and Escape goes back one step at a time.
  await popover(page).getByLabel("線の色", { exact: true }).click();
  for (const accent of [2, 3]) {
    await swatch(page, `テーマの色 アクセント ${accent}`).click();
    await frames(page);
    expect(await element(page, "shape")).toMatchObject({ line: { color: { kind: "theme", value: `accent${accent}` } } });
  }
  expect(await focused(page)).toBe("テーマの色 アクセント 3");
  await page.keyboard.press("Control+z");
  expect(await element(page, "shape")).toMatchObject({ line: { color: { value: "accent2" } } });
  const steps: string[] = [];
  for (let i = 0; i < 3; i++) {
    await page.keyboard.press("Escape");
    await frames(page);
    steps.push(await focused(page));
  }
  expect(steps).toEqual(["線の色", "線", await page.locator(".pg-canvas").getAttribute("aria-label")]);
  expect(await page.evaluate(() => window.playground.canvas.state.selection)).toEqual(["shape"]);

  // A list inside the popover changes the line without closing the popover.
  await control(page, "線").click();
  await popover(page).getByRole("combobox", { name: "線の種類", exact: true }).click();
  await page.locator(".pg-list-popover").getByRole("option", { name: "破線", exact: true }).click();
  await frames(page);
  expect(await element(page, "shape")).toMatchObject({ line: { dash: "dash" } });
  await expect(popover(page)).toBeVisible();
  // A press outside closes it, and applies the value that was typed.
  await popover(page).getByLabel("線の太さ(pt)", { exact: true }).fill("5");
  await page.locator(".pg-stage").click({ position: { x: 5, y: 5 } });
  await expect(popover(page)).toBeHidden();
  expect(await element(page, "shape")).toMatchObject({ line: { width: 63500 } });
});

test("a press on another button closes a popover and leaves the keyboard with the selection", async ({ page }) => {
  await open(page, ELEMENTS());
  await select(page, "text");
  await control(page, "大きさ").click();
  await expect(popover(page).getByLabel("文字の大きさ(pt)", { exact: true })).toBeFocused();
  await control(page, "太字").click();
  await expect(popover(page)).toHaveCount(0);
  await page.keyboard.press("Delete");
  expect(await element(page, "text")).toBeUndefined();
});

test("the keyboard reaches the bubble and comes back to the text", async ({ page }) => {
  await open(page, ELEMENTS());
  await page.evaluate(() => {
    window.playground.canvas.startEditing("text");
    window.playground.canvas.text.setSelection(1, 2);
  });
  await frames(page);
  await page.keyboard.press("Alt+F10");
  expect(await focused(page)).toBe("大きさ");
  await expect(page.locator(".pg-bubble-tip")).toBeVisible();
  await page.keyboard.press("ArrowRight");
  expect(await focused(page)).toBe("太字");
  await expect(page.locator(".pg-bubble-tip")).toHaveText("太字　Ctrl+B");
  await page.keyboard.press("Enter");
  await frames(page);
  expect(await focused(page)).toBe("太字");
  await expect(control(page, "太字")).toHaveAttribute("aria-pressed", "true");
  await page.keyboard.press("Home");
  await page.keyboard.press("ArrowDown");
  await frames(page);
  await page.keyboard.type("30");
  await page.keyboard.press("Enter");
  await frames(page);
  await page.keyboard.press("Escape");
  expect(await focused(page)).toBe("大きさ");
  expect(await element(page, "text")).toMatchObject({
    text: { paragraphs: [{ inlines: [{ text: "継" }, { text: "続", style: { size: 3000, bold: true } }, { text: "率" }] }] },
  });
  // The selected character is still selected, so what is typed takes its place.
  await page.keyboard.press("Escape");
  await page.keyboard.type("X");
  const { text: body } = (await element(page, "text")) as { text: ReturnType<typeof text> };
  expect(body.paragraphs[0]!.inlines.map((inline) => (inline.type === "text" ? inline.text : ""))).toContain("継X率");

  // Every control has one Tab stop between them.
  await page.keyboard.press("Escape");
  await page.keyboard.press("Alt+F10");
  await page.keyboard.press("End");
  expect(await focused(page)).toBe("そのほか");
  await page.keyboard.press("Enter");
  await expect(page.getByRole("menu")).toBeVisible();
  await expect(control(page, "そのほか")).toHaveAttribute("aria-expanded", "true");
  await page.keyboard.press("Escape");
  expect(await focused(page)).toBe("そのほか");
  await page.keyboard.press("Tab");
  expect(await page.evaluate(() => !!document.activeElement?.closest(".pg-bubble"))).toBe(false);
});

test("every control is reachable in a narrow window", async ({ page }) => {
  await page.setViewportSize({ width: 320, height: 700 });
  await open(page, ELEMENTS());
  for (const id of ["shape", "text", "image", "table", "line"]) {
    await select(page, id);
    expect(await measure(page), id).toMatchObject({ onCanvas: true });
  }
  await select(page, "shape");
  await expect(control(page, "塗り")).toBeVisible();
  await expect(control(page, "太字")).toBeHidden();
  await control(page, "そのほか").click();
  // What did not fit comes first, then the menu of a right click.
  const items = await page.getByRole("menuitem").allTextContents();
  expect(items.slice(0, 8)).toEqual(["大きさ…", "太字", "斜体", "下線", "文字の色…", "揃え…", "箇条書き…", "書式をコピー"]);
  await page.getByRole("menuitem", { name: "太字", exact: true }).click();
  expect(await element(page, "shape")).toMatchObject({ text: { paragraphs: [{ inlines: [{ style: { bold: true } }] }] } });
  await control(page, "そのほか").click();
  await page.getByRole("menuitem", { name: "大きさ…", exact: true }).click();
  await popover(page).getByRole("option", { name: "24 pt", exact: true }).click();
  expect(await element(page, "shape")).toMatchObject({ text: { paragraphs: [{ inlines: [{ style: { size: 2400 } }] }] } });
  const box = (await popover(page).boundingBox())!;
  expect(box.x).toBeGreaterThanOrEqual(0);
  expect(box.x + box.width).toBeLessThanOrEqual(320);
  await page.keyboard.press("Escape");
  await control(page, "そのほか").click();
  await page.getByRole("menuitem", { name: "文字の色…", exact: true }).click();
  await swatch(page, "テーマの色 アクセント 2").click();
  expect(await element(page, "shape")).toMatchObject({
    text: { paragraphs: [{ inlines: [{ style: { color: { kind: "theme", value: "accent2" } } }] }] },
  });
});

test("the bubble stays on the canvas when the window gets smaller, and off the handles when a change moves the selection", async ({
  page,
}) => {
  await open(page, ELEMENTS());
  await page.evaluate(() => window.playground.canvas.view.setZoom(1));
  await select(page, "low");
  expect(await measure(page)).toMatchObject({ covered: 0, onCanvas: true });
  for (const [width, height] of [
    [760, 600],
    [760, 480],
    [1280, 600],
  ] as const) {
    await page.setViewportSize({ width, height });
    // The window tells of its size one frame late.
    await frames(page);
    await frames(page);
    expect(await measure(page), `${width}x${height}`).toMatchObject({ covered: 0, onCanvas: true });
  }

  // The pointer rests where the bubble comes up. Only a pointer that moves on the bubble keeps it in place.
  await select(page, "shape");
  const box = (await page.locator(".pg-bubble").boundingBox())!;
  await select(page);
  await page.mouse.move(box.x + 20, box.y + 20);
  await select(page, "shape");
  await page.evaluate(() => {
    const { canvas } = window.playground;
    const { frame } = canvas.editor.deck.slides[0]!.elements.find(({ id }) => id === "shape")!;
    canvas.execute([{ type: "setElementProps", elementId: "shape", props: { frame: { ...frame, y: frame.y + 400000 } } }]);
  });
  await frames(page);
  expect(await measure(page)).toMatchObject({ covered: 0, side: "below", gap: 12 });
});
