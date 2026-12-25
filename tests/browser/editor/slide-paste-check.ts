import assert from "node:assert/strict";
import {
  addSlide,
  createDeck,
  createFrame,
  createImage,
  createShape,
  createTable,
  type Deck,
  Editor,
  setPlainText,
} from "@ptica/extension-office/model";
import type { Page } from "playwright";
import { exportPptx, loadDocument } from "../../fixtures/office-sdk.ts";
import { measurementFonts, serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1280, height: 800 }, launchOptions: measurementFonts });

const PNG = Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg==", "base64");

function documentWith(titles: string[], change: (deck: Deck) => void = () => {}): Deck {
  const deck = createDeck();
  change(deck);
  const editor = new Editor(deck);
  for (const [i, title] of titles.entries()) {
    assert.ok(editor.transact({ operations: addSlide(editor.deck, `s${i}`, i) }).ok);
    assert.ok(editor.transact({ operations: setPlainText(editor.deck, { elementId: editor.deck.slides[i]!.elements[0]!.id }, title) }).ok);
  }
  return editor.deck;
}
/** A document in 4:3 with colors of its own, a band and a logo on its master, a photo and a table. */
function foreign(): Deck {
  const deck = documentWith(["写真", "表紙", "表"], (deck) => {
    deck.slideSize = { cx: 9144000, cy: 6858000 };
    const master = deck.masters![0]!;
    master.theme = structuredClone(deck.theme);
    Object.assign(master.theme.colors, { lt1: "FFF4E0", accent1: "C25A00" });
    deck.assets = ["logo", "photo"].map((id) => ({
      ...{ id, kind: "image", uri: `asset:${id}`, mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 },
    })) as Deck["assets"];
    master.elements.push(
      createShape("band", "rect", createFrame(0, 0, 9144000, 250000), {
        fill: { kind: "solid", color: { kind: "theme", value: "accent1" } },
      }),
      createImage("master-logo", "logo", createFrame(8000000, 300000, 500000, 500000)),
    );
  });
  const editor = new Editor(deck);
  for (const [slideId, element] of [
    ["s0", createImage("slide-photo", "photo", createFrame(1000000, 2000000, 2000000, 2000000))],
    ["s2", createTable("table", createFrame(1000000, 2000000, 6000000, 2000000), 3, 3)],
  ] as const)
    assert.ok(editor.transact({ operations: [{ type: "insertElement", slideId, parentId: null, index: 9, element }] }).ok);
  return editor.deck;
}

test("slide-paste-check", async ({ context }) => {
  await context.grantPermissions(["clipboard-read", "clipboard-write"]);
  const errors: string[] = [];
  const open = async (deck: Deck, images: Record<string, number[]> = {}) => {
    const page = await context.newPage();
    page.on("pageerror", (e) => errors.push(e.message));
    page.setDefaultTimeout(15000);
    await page.goto(serverURL("playground"));
    await page.evaluate(
      ([deck, images]) =>
        window.playground.replaceDocument(
          deck,
          Object.fromEntries(Object.entries(images).map(([id, bytes]) => [id, Uint8Array.from(bytes)])),
        ),
      [deck, images] as const,
    );
    return page;
  };
  const read = (page: Page) => page.evaluate(() => window.playground.canvas.editor.deck);
  const thumb = (page: Page, index: number) => page.locator(".pg-thumb").nth(index);

  const from = await open(foreign(), { logo: [...PNG], photo: [...PNG, 0] });
  await thumb(from, 0).click();
  await thumb(from, 2).click({ modifiers: ["ControlOrMeta"] });
  await from.keyboard.press("ControlOrMeta+c");

  const to = await open(documentWith(["一", "二"]));
  const before = await read(to);
  await thumb(to, 0).click();
  await to.keyboard.press("ControlOrMeta+v");
  const bar = to.getByRole("group", { name: "貼り付け方", exact: true });
  await bar.waitFor();
  const kept = await read(to);
  assert.deepEqual(
    kept.slides.map(({ elements }) => elements.length),
    [2, 3, 3, 2],
  );
  assert.deepEqual([kept.masters!.length, kept.assets.length], [2, 2]);
  const colorOf = (index: number) =>
    thumb(to, index)
      .locator(".cx-slide")
      .evaluate((node) => getComputedStyle(node).backgroundColor);
  await thumb(to, 1).locator(".cx-slide img, .cx-slide image").first().waitFor();
  assert.equal(await colorOf(1), "rgb(255, 244, 224)");
  // The bar stands beside the last of the slides, and leaves the list alone.
  const [box, last] = [(await bar.boundingBox())!, (await thumb(to, 2).boundingBox())!];
  assert.ok(box.x >= last.x + last.width && Math.abs(box.y - last.y) < 2, JSON.stringify({ box, last }));

  // The keyboard reaches the bar from the list.
  await to.keyboard.press("Alt+F10");
  await to.keyboard.press("ArrowRight");
  const fitted = await read(to);
  assert.deepEqual([fitted.masters, fitted.masterLayouts], [before.masters, before.masterLayouts]);
  assert.deepEqual(fitted.slides[1]!.elements[0]!.frame, before.slides[0]!.elements[0]!.frame);
  assert.equal(await bar.getByRole("radio", { name: "この文書に合わせる", exact: true }).getAttribute("aria-checked"), "true");
  await to.waitForFunction(() => {
    const slide = document.querySelectorAll(".pg-thumb")[1]?.querySelector(".cx-slide");
    return slide && getComputedStyle(slide).backgroundColor === "rgb(255, 255, 255)";
  });
  await bar.getByRole("radio", { name: "元の見た目のまま", exact: true }).click();
  await bar.getByRole("radio", { name: "端まで広げる", exact: true }).click();
  const covering = await read(to);
  const photo = (deck: Deck) => deck.slides[1]!.elements.find(({ type }) => type === "image")!.frame.cx;
  assert.deepEqual([photo(kept), photo(covering)], [2000000, 2666667]);

  // Everything since the paste is one step of undo.
  await to.keyboard.press("ControlOrMeta+z");
  await bar.waitFor({ state: "detached" });
  assert.deepEqual(await read(to), before);
  assert.equal(await to.evaluate(() => window.playground.canvas.editor.canUndo), false);
  await to.keyboard.press("ControlOrMeta+Shift+z");
  assert.deepEqual(await read(to), covering);

  // The same slides again find their images, and the master that was made to fit in the same way.
  await thumb(to, 2).click();
  await to.keyboard.press("ControlOrMeta+v");
  await to.waitForFunction(() => window.playground.canvas.editor.deck.slides.length === 6);
  await bar.getByRole("radio", { name: "端まで広げる", exact: true }).click();
  const twice = await read(to);
  assert.deepEqual([twice.masters!.length, twice.assets.length], [2, 2]);
  const saved = loadDocument(new Uint8Array(await to.evaluate(() => Array.from(window.playground.save()))));
  assert.deepEqual(saved.deck, twice);
  assert.deepEqual(
    saved.deck.assets.map(({ id }) => saved.images[id]!.length).toSorted((a, b) => a - b),
    [PNG.length, PNG.length + 1],
  );
  const pptx = await exportPptx(twice, { resolveAsset: () => PNG });
  assert.deepEqual(
    pptx.diagnostics.filter(({ severity }) => severity === "error"),
    [],
  );
  assert.deepEqual(errors, []);
});
