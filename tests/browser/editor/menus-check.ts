// The context menus and the clipboard in a real browser: sizes and places, the text that stays selected, and what other
// programs give.

import {
  createDeck,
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
  type SlideElement,
} from "@ptica/extension-office/model";
import { expect, type Page } from "playwright/test";
import { PNG } from "pngjs";
import { takeTool } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1280, height: 800 }, permissions: ["clipboard-read", "clipboard-write"] });

/** The most a menu takes of the height of the window, by the design. */
const MENU_HEIGHT = 480;
const EMU = 9525;
const box = (x: number, y: number, width = 200, height = 100) => createFrame(x * EMU, y * EMU, width * EMU, height * EMU);
const text = createTextBody([createParagraph([createTextRun("既存顧客の継続率を引き上げる")])]);
const shape = (id: string, x: number, y = 300) => createShape(id, "rect", box(x, y), { text });

const png = (width: number, height: number) => {
  const image = new PNG({ width, height });
  image.data.fill(200);
  return [...PNG.sync.write(image)];
};

async function open(page: Page, ...slides: SlideElement[][]): Promise<void> {
  await page.goto(serverURL("playground"));
  const deck = createDeck();
  deck.assets.push({ id: "p", kind: "image", uri: "asset:p", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
  deck.slides.push(...slides.map((elements, i) => ({ ...createSlide(`s${i}`, elements), masterLayoutId: deck.defaultMasterLayoutId! })));
  await page.evaluate(({ deck, image }) => window.playground.replaceDocument(deck, { p: new Uint8Array(image) }), {
    deck,
    image: png(1, 1),
  });
  await page.locator(".pg-canvas").focus();
}
const element = (page: Page, id: string) => page.locator(`.pg-canvas .cx-element[data-element-id="${id}"]`).first();
const menus = (page: Page) => page.locator(".pg-context-menu");
const item = (page: Page, name: string) => menus(page).last().locator("button").filter({ hasText: name }).first();
const choose = async (page: Page, ...names: string[]) => {
  for (const name of names) await page.getByRole("menuitem", { name, exact: true }).click();
};
const elements = (page: Page) =>
  page.evaluate(() => {
    const { canvas } = window.playground;
    return canvas.editor.deck.slides[canvas.state.slideIndex]!.elements;
  });
const last = async (page: Page) => (await elements(page)).at(-1)!;
const words = async (page: Page, id: string) => {
  const found = (await elements(page)).find((element) => element.id === id);
  return (
    found?.type === "shape" && found.text!.paragraphs.map(({ inlines }) => inlines.map((run) => run.type === "text" && run.text).join(""))
  );
};

/** Opens every submenu of the open menu, and tells which menus do not show whole, by the name of the menu. */
async function cutOff(page: Page, name: string): Promise<string[]> {
  const whole = (at: number) =>
    menus(page)
      .nth(at)
      .evaluate((menu, most) => {
        const { x, y, right, bottom, height } = menu.getBoundingClientRect();
        const inside = x >= 0 && y >= 0 && right <= innerWidth && bottom <= innerHeight;
        return inside && height <= most && menu.scrollHeight <= menu.clientHeight;
      }, MENU_HEIGHT);
  const problems = (await whole(0)) ? [] : [name];
  const parents = menus(page).first().locator('[aria-haspopup="menu"]');
  for (let i = 0; i < (await parents.count()); i++) {
    await parents.nth(i).click();
    if (!(await whole(1))) problems.push(`${name}: ${await parents.nth(i).textContent()}`);
  }
  await page.keyboard.press("Escape");
  return problems;
}

test("menus-check", async ({ page }) => {
  // Every menu and submenu shows whole.
  await open(
    page,
    [shape("a", 200), shape("b", 700), createGroup("g", [shape("c", 200, 500), shape("d", 700, 500)])],
    [createImage("image", "p", box(300, 200)), createLine("line", { x: 6000000, y: 1000000 }, { x: 9000000, y: 1000000 })],
    [createTable("table", box(300, 200, 600, 200), 3, 3)],
    [],
  );
  const problems: string[] = [];
  const selected = async (slide: number, ids: string[]) => {
    await page.evaluate(
      ([slide, ids]) => {
        window.playground.canvas.selectSlide(slide as number);
        window.playground.canvas.select(ids as string[]);
      },
      [slide, ids] as const,
    );
    await page.locator(".pg-canvas").focus();
    await page.keyboard.press("Shift+F10");
    await expect(menus(page)).toHaveCount(1);
    problems.push(...(await cutOff(page, `slide ${slide} ${ids.join()}`)));
  };
  await selected(0, ["a"]);
  await selected(0, ["a", "b"]);
  await selected(0, ["g"]);
  await selected(1, ["image"]);
  await selected(1, ["line"]);
  await selected(2, ["table"]);
  await selected(3, []);
  await page.evaluate(() => window.playground.canvas.selectSlide(2));
  const cell = page.locator('.pg-canvas [data-element-id="table"] .cx-cell').nth(4);
  await cell.click();
  await cell.click({ button: "right" });
  problems.push(...(await cutOff(page, "cells")));
  await cell.dblclick();
  await page.keyboard.press("Shift+F10");
  problems.push(...(await cutOff(page, "the text of a cell")));
  expect(problems).toEqual([]);
});

test("a menu of the keyboard opens beside the selection, not over it", async ({ page }) => {
  await open(page, [shape("a", 200), shape("b", 900, 500)], [createTable("table", box(300, 200, 600, 200), 3, 3)]);
  const over = async (selection: { x: number; y: number; width: number; height: number }) => {
    const menu = (await menus(page).boundingBox())!;
    await page.keyboard.press("Escape");
    return (
      menu.x < selection.x + selection.width &&
      selection.x < menu.x + menu.width &&
      menu.y < selection.y + selection.height &&
      selection.y < menu.y + menu.height
    );
  };
  for (const id of ["a", "b"]) {
    await page.evaluate((id) => window.playground.canvas.select([id]), id);
    await page.keyboard.press("Shift+F10");
    expect(await over((await element(page, id).boundingBox())!), id).toBe(false);
  }
  await page.evaluate(() => window.playground.canvas.selectSlide(1));
  const cell = page.locator('.pg-canvas [data-element-id="table"] .cx-cell').nth(8);
  await cell.click();
  await cell.click();
  await page.keyboard.press("Shift+F10");
  expect(await over((await cell.boundingBox())!), "cell").toBe(false);
});

test("the menu of the edited text works on the selected text, and the text stays in editing", async ({ page }) => {
  await open(page, [createTextBox("text", box(200, 300, 800, 80), text)]);
  const editing = page.locator('.pg-canvas [contenteditable="true"]');
  const selection = () => page.evaluate(() => String(getSelection()).replaceAll("\u200b", ""));
  await element(page, "text").dblclick();
  await expect(editing).toBeVisible();
  await page.keyboard.press("Home");
  for (let i = 0; i < 4; i++) await page.keyboard.press("Shift+ArrowRight");
  expect(await selection()).toBe("既存顧客");
  const { x, y, width, height } = await page.evaluate(() => getSelection()!.getRangeAt(0).getBoundingClientRect().toJSON() as DOMRect);
  const rightClick = () => page.mouse.click(x + width / 2, y + height / 2, { button: "right" });
  await rightClick();
  await expect(menus(page)).toBeVisible();
  expect(await selection()).toBe("既存顧客");
  await page.keyboard.press("Escape");
  await expect(editing).toBeFocused();
  expect(await selection()).toBe("既存顧客");

  await rightClick();
  await choose(page, "コピー");
  expect(await page.evaluate(() => navigator.clipboard.readText())).toBe("既存顧客");
  await page.keyboard.press("End");
  await page.keyboard.press("Shift+F10");
  await expect(item(page, "コピー")).toBeDisabled();
  await choose(page, "貼り付け");
  await expect.poll(() => words(page, "text")).toEqual(["既存顧客の継続率を引き上げる既存顧客"]);
  await expect(editing).toBeFocused();
  await page.keyboard.press("Shift+F10");
  await choose(page, "すべて選択");
  expect(await selection()).toBe("既存顧客の継続率を引き上げる既存顧客");
  await page.keyboard.press("Shift+F10");
  await choose(page, "切り取り");
  await expect.poll(() => words(page, "text")).toEqual([""]);
  await expect(editing).toBeFocused();
});

test("the menu pastes what another program copied, where the person opened it", async ({ page }) => {
  await open(page, []);
  const copy = (types: Record<string, string | number[]>) =>
    page.evaluate(async (types) => {
      const content = Object.entries(types).map(([type, value]) => {
        const part = typeof value === "string" ? value : new Uint8Array(value);
        return [type, new Blob([part], { type })] as const;
      });
      await navigator.clipboard.write([new ClipboardItem(Object.fromEntries(content))]);
    }, types);
  const slide = page.locator(".pg-canvas");
  const { width } = (await slide.boundingBox())!;
  const scale = createDeck().slideSize.cx / width;
  const pasteAt = async (x: number, y: number) => {
    await page.evaluate(() => window.playground.canvas.select([]));
    const { length } = await elements(page);
    await slide.click({ button: "right", position: { x, y } });
    await choose(page, "貼り付け");
    await expect.poll(async () => (await elements(page)).length).toBe(length + 1);
    return last(page);
  };
  const near = (value: number, place: number) => expect(Math.abs(value - place * scale)).toBeLessThan(2 * scale);

  await copy({ "text/plain": "ほかのアプリの文字" });
  const pasted = await pasteAt(40, 30);
  expect(await words(page, pasted.id)).toEqual(["ほかのアプリの文字"]);
  near(pasted.frame.x, 40);
  near(pasted.frame.y, 30);
  await copy({ "text/plain": "a\tb", "text/html": "<table><tr><td>a</td><td>b</td></tr></table>" });
  const table = await pasteAt(40, 200);
  expect(table.type).toBe("table");
  // The table tool makes another one, also while text is edited, and in a free place.
  await element(page, pasted.id).dblclick();
  await takeTool(page, "表", "表計算からコピーした表を貼り付け");
  await expect.poll(async () => (await elements(page)).map(({ type }) => type)).toEqual(["shape", "table", "table"]);
  expect(await words(page, pasted.id)).toEqual(["ほかのアプリの文字"]);
  const { frame } = await last(page);
  expect(frame.y + frame.cy <= table.frame.y || frame.y >= table.frame.y + table.frame.cy).toBe(true);
  await expect(slide).toBeFocused();
  await copy({ "image/png": png(40, 20) });
  const image = await pasteAt(width - 20, 20);
  expect([image.type, image.frame.x + image.frame.cx]).toEqual(["image", createDeck().slideSize.cx]);

  // The format of Ptica goes through the clipboard of the system to another page.
  await page.keyboard.press("Control+c");
  const other = await page.context().newPage();
  await open(other, []);
  await other.locator(".pg-canvas").click({ button: "right", position: { x: 40, y: 30 } });
  await choose(other, "貼り付け");
  await expect
    .poll(async () => (await elements(other)).map(({ type, frame }) => ({ type, frame })))
    .toEqual([{ type: "image", frame: image.frame }]);
});

test("a drop goes where the person drops it, and an empty picture placeholder takes an image", async ({ page }) => {
  const placeholder = { ...createShape("picture", "rect", box(700, 100, 300, 300)), placeholder: { kind: "picture" as const } };
  await open(page, [placeholder]);
  const slide = page.locator(".pg-canvas");
  const { x, y, width } = (await slide.boundingBox())!;
  const scale = createDeck().slideSize.cx / width;
  const drag = (types: readonly string[], at: { x: number; y: number }, images: number[][] = []) =>
    page.evaluate(
      ({ types, at, images }) => {
        const dataTransfer = new DataTransfer();
        for (const image of images) dataTransfer.items.add(new File([new Uint8Array(image)], "photo.png", { type: "image/png" }));
        if (!images.length) dataTransfer.setData("text/plain", "落とした文字");
        const target = document.elementFromPoint(at.x, at.y)!;
        for (const type of types)
          target.dispatchEvent(new DragEvent(type, { bubbles: true, cancelable: true, clientX: at.x, clientY: at.y, dataTransfer }));
      },
      { types, at, images },
    );
  await drag(["dragover", "drop"], { x: x + 50, y: y + 40 });
  const dropped = await last(page);
  expect(Math.abs(dropped.frame.x - 50 * scale)).toBeLessThan(2 * scale);
  expect(Math.abs(dropped.frame.y - 40 * scale)).toBeLessThan(2 * scale);

  const over = (await element(page, "picture").boundingBox())!;
  const middle = { x: over.x + over.width / 2, y: over.y + over.height / 2 };
  await drag(["dragover"], middle, [png(40, 20)]);
  const outline = page.locator('[data-pointed="picture"]');
  await expect(outline).toBeVisible();
  await drag(["drop"], middle, [png(40, 20)]);
  await expect.poll(async () => (await elements(page)).find(({ id }) => id === "picture")!.type).toBe("image");
  await expect(outline).toBeHidden();

  // The first of several images goes to the point, and the next one where it does not cover the first.
  await drag(["drop"], { x: x + 60, y: y + 200 }, [png(40, 20), png(40, 20)]);
  await expect.poll(async () => (await elements(page)).length).toBe(4);
  const [first, second] = (await elements(page)).slice(-2);
  expect(Math.abs(first!.frame.x - 60 * scale)).toBeLessThan(2 * scale);
  expect(second!.frame.x).toBeGreaterThanOrEqual(first!.frame.x + first!.frame.cx);
});
