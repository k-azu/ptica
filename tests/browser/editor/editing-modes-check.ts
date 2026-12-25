// How a person starts and ends each kind of editing on the slide, and what is selected afterwards.
import { locateElement } from "@ptica/core/app-api";
import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createImage,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextRun,
  type ImageElement,
  points,
  type SlideElement,
} from "@ptica/extension-office/model";
import type { Locator, Page } from "playwright";
import { expect } from "playwright/test";
import { PNG } from "pngjs";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1280, height: 800 } });

const at = (x: number, y: number, w: number, h: number) => createFrame(points(x), points(y), points(w), points(h));
const CROP = { left: 20000, right: 20000, top: 20000, bottom: 20000 };

/** Opens a document with these elements on its slide. Its asset "picture" is a dark square. */
async function open(page: Page, elements: SlideElement[]): Promise<void> {
  const errors: string[] = [];
  page.on("pageerror", (error) => errors.push(error.message));
  await page.goto(serverURL("playground").replace("?zoom=actual", ""));
  const png = new PNG({ width: 60, height: 60 });
  for (let i = 0; i < png.data.length; i += 4) png.data.set([20, 40, 60, 255], i);
  const deck = createEmptyDeck();
  deck.assets = [{ id: "picture", kind: "image", uri: "asset:picture", mimeType: "image/png", pixelWidth: 60, pixelHeight: 60 }];
  deck.slides = [createSlide("s", elements)];
  await page.evaluate(({ deck, bytes }) => window.playground.replaceDocument(deck, { picture: new Uint8Array(bytes) }), {
    deck,
    bytes: [...PNG.sync.write(png)],
  });
  expect(errors).toEqual([]);
}
const drawn = (page: Page, id: string) => page.locator(`.pg-canvas .cx-element[data-element-id="${id}"]`).first();
const bubble = (page: Page, name: string) => page.locator(".pg-bubble").getByRole("button", { name, exact: true });
const state = (page: Page) =>
  page.evaluate(() => {
    const { mode, selection } = window.playground.canvas.state;
    return { mode: mode.kind, selection: [...selection] };
  });
const element = async (page: Page, id: string) =>
  locateElement(await page.evaluate(() => window.playground.canvas.editor.deck), id)!.element;
const center = async (locator: Locator) => {
  const box = (await locator.boundingBox())!;
  return { x: box.x + box.width / 2, y: box.y + box.height / 2 };
};
async function drag(page: Page, from: { x: number; y: number }, dx: number, dy: number): Promise<void> {
  await page.mouse.move(from.x, from.y);
  await page.mouse.down();
  await page.mouse.move(from.x + dx, from.y + dy, { steps: 4 });
  await page.mouse.up();
}
/** A place of the slide with nothing on it. */
async function pressBeside(page: Page): Promise<void> {
  const box = (await page.locator(".pg-canvas").boundingBox())!;
  await page.mouse.click(box.x + 8, box.y + 8);
}

test("cropping starts with a double click or in the bubble, and ends with Enter, 完了, a press outside, Escape or やめる", async ({
  page,
}) => {
  await open(page, [
    createImage("image", "picture", at(300, 150, 240, 180), { crop: CROP }),
    createShape("other", "rect", at(700, 400, 60, 60), { text: createTextBody([createParagraph([createTextRun("図形")])]) }),
  ]);
  const image = async () => (await element(page, "image")) as ImageElement;
  const starts = {
    "a double click": () => drawn(page, "image").dblclick(),
    "the bubble": async () => {
      await drawn(page, "image").click();
      await bubble(page, "切り抜き").click();
    },
  };
  const ends: [string, () => Promise<void>, boolean][] = [
    ["Enter", () => page.keyboard.press("Enter"), true],
    ["完了", () => bubble(page, "完了").click(), true],
    ["a press outside", () => pressBeside(page), true],
    ["Escape", () => page.keyboard.press("Escape"), false],
    ["やめる", () => bubble(page, "やめる").click(), false],
  ];
  for (const [start, begin] of Object.entries(starts)) {
    for (const [end, finish, keeps] of ends) {
      const way = `${start}, ${end}`;
      await pressBeside(page);
      const before = await image();
      await begin();
      expect(await state(page), way).toEqual({ mode: "crop", selection: ["image"] });
      await drag(page, await center(drawn(page, "image")), 24, 12);
      await drag(page, await center(page.getByRole("button", { name: "画像の右を切り抜き", exact: true })), -20, 0);
      const cropped = await image();
      expect(cropped.crop.left, way).toBeLessThan(before.crop.left);
      expect(cropped.frame.cx, way).toBeLessThan(before.frame.cx);
      await finish();
      expect(await state(page), way).toEqual({ mode: "select", selection: ["image"] });
      expect(await image(), way).toEqual(keeps ? cropped : before);
      if (!keeps) continue;
      await page.keyboard.press("Control+z");
      expect(await image(), `${way}, then one undo`).toEqual(before);
    }
  }
  // The keys work at once after the button of the bubble went away with its mode.
  await bubble(page, "切り抜き").click();
  await page.keyboard.press("ArrowRight");
  expect((await image()).crop.left).toBeLessThan(CROP.left);
  await drawn(page, "other").click();
  expect(await state(page)).toEqual({ mode: "select", selection: ["other"] });
});

test("the parts of a picture that are cut off show dimmed while it is cropped", async ({ page }) => {
  await open(page, [createImage("image", "picture", at(300, 150, 240, 180), { crop: CROP })]);
  const box = (await drawn(page, "image").boundingBox())!;
  /** The color of the pixel in the middle of the frame, and of one just outside its left edge. */
  const colors = async () => {
    await page.mouse.move(4, 400);
    const shot = PNG.sync.read(await page.screenshot());
    const color = (x: number, y: number) => [...shot.data.subarray((Math.round(y) * shot.width + Math.round(x)) * 4).subarray(0, 3)];
    return { inside: color(box.x + box.width / 2, box.y + box.height / 2), outside: color(box.x - 20, box.y + box.height / 3) };
  };
  expect(await colors()).toEqual({ inside: [20, 40, 60], outside: [255, 255, 255] });
  await drawn(page, "image").dblclick();
  const { inside, outside } = await colors();
  expect(inside).toEqual([20, 40, 60]);
  for (const value of outside) {
    expect(value).toBeGreaterThan(100);
    expect(value).toBeLessThan(200);
  }
  await page.keyboard.press("Enter");
  expect((await colors()).outside).toEqual([255, 255, 255]);
});

test("a double click goes into a group, and Escape or a press beside the group goes back to it", async ({ page }) => {
  await open(page, [
    createGroup("group", [
      createShape("a", "rect", at(200, 150, 100, 100), { text: createTextBody([createParagraph([createTextRun("一")])]) }),
      createShape("b", "rect", at(400, 150, 100, 100)),
    ]),
  ]);
  for (const leave of [() => page.keyboard.press("Escape"), () => pressBeside(page)]) {
    await drawn(page, "a").dblclick();
    expect(await state(page)).toEqual({ mode: "select", selection: ["a"] });
    await leave();
    expect(await state(page)).toEqual({ mode: "select", selection: ["group"] });
  }
  await pressBeside(page);
  expect((await state(page)).selection).toEqual([]);
});
