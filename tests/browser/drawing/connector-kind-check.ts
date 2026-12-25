import assert from "node:assert/strict";
import { connectorKind } from "@ptica/core/engine";
import { connectorPathPoints, lineEndpoints } from "@ptica/extension-office/app-api";
import {
  addConnector,
  createEmptyDeck,
  createFrame,
  createShape,
  createSlide,
  Editor,
  points,
  type ShapeElement,
} from "@ptica/extension-office/model";
import type { Page } from "playwright";
import { openFields, settled } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1600, height: 1100 } });

const BACK = "自動の通り道に戻す";
const read = (page: Page) => page.evaluate(() => window.playground.canvas.editor.deck.slides[0]!.elements[2] as ShapeElement);
const bend = async (page: Page) => connectorPathPoints(await read(page))[1]!.x;
/** The middle of what a locator finds, on the screen. */
async function middle(page: Page, selector: string) {
  const { x, y, width, height } = (await page.locator(selector).boundingBox())!;
  return { x: x + width / 2, y: y + height / 2 };
}
async function drag(page: Page, from: { x: number; y: number }, dx: number, dy: number) {
  // Alt places it freely, so that nothing else on the slide decides where it goes.
  await page.keyboard.down("Alt");
  await page.mouse.move(from.x, from.y);
  await page.mouse.down();
  await page.mouse.move(from.x + dx, from.y + dy, { steps: 6 });
  await page.mouse.up();
  await page.keyboard.up("Alt");
  await settled(page);
}

// A person turns a line into a curve that follows its shapes, bends it, and puts it back.
test("connector-kind-check", async ({ page }) => {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createShape("a", "rect", createFrame(points(80), points(80), points(120), points(80))),
      createShape("b", "rect", createFrame(points(600), points(260), points(120), points(80))),
    ]),
  );
  const editor = new Editor(deck);
  assert.ok(editor.transact({ operations: addConnector(deck, "c", "a", "b", "straight", { startSide: "right", endSide: "left" }) }).ok);
  await page.goto(serverURL("playground"));
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), editor.deck);

  // On the line: it is in the middle between its ends.
  const canvas = (await page.locator(".pg-canvas").boundingBox())!;
  const screen = ({ x, y }: { x: number; y: number }) => ({
    x: canvas.x + (x * canvas.width) / deck.slideSize.cx,
    y: canvas.y + (y * canvas.width) / deck.slideSize.cx,
  });
  const center = screen({ x: points(400), y: points(210) });
  await page.mouse.click(center.x, center.y);
  const popover = page.locator(".pg-bubble-popover");
  await page.locator('.pg-bubble [aria-label="経路"]').click();
  await popover.getByRole("option", { name: "曲線" }).click();
  await settled(page);
  assert.equal(connectorKind(await read(page)), "curved");
  assert.equal(await popover.getByRole("button", { name: BACK }).isDisabled(), true);
  await page.keyboard.press("Escape");

  // The hit area is the curve. Elsewhere in its box the slide gets the press, also on the corner that an elbow would have.
  const at = ({ x, y }: { x: number; y: number }) =>
    page.evaluate(([x, y]) => document.elementFromPoint(x!, y!)?.closest<HTMLElement>("[data-element-id]")?.dataset.elementId, [x, y]);
  await page.evaluate(() => window.playground.canvas.select([]));
  const drawn = page.locator('.pg-canvas .cx-element[data-element-id="c"] path').last();
  const onCurve = await drawn.evaluate((node) => {
    const path = node as unknown as SVGPathElement;
    const matrix = path.getScreenCTM()!;
    return [0.1, 0.25, 0.5, 0.75, 0.9].map((share) => {
      const { x, y } = path.getPointAtLength(path.getTotalLength() * share).matrixTransform(matrix);
      return { x, y };
    });
  });
  for (const point of onCurve) assert.equal(await at(point), "c", "The curve can be pressed along its whole length");
  assert.notEqual(await at(screen({ x: points(400), y: points(120) })), "c");
  await page.mouse.click(onCurve[1]!.x, onCurve[1]!.y);
  assert.deepEqual(await page.evaluate(() => window.playground.canvas.state.selection), ["c"]);

  // The handle is on the curve.
  const handle = '[data-handle="adjust:0"]';
  const mark = await middle(page, handle);
  assert.ok(Math.hypot(mark.x - onCurve[2]!.x, mark.y - onCurve[2]!.y) < 1.5, "The handle is in the middle of the curve");
  assert.equal(await page.locator('[data-handle^="segment:"]').count(), 0);

  // The curve finds its way again when a shape moves, until a person bends it.
  await drag(page, await middle(page, '.pg-canvas .cx-element[data-element-id="b"]'), 60, 40);
  const followed = await read(page);
  assert.equal(followed.routing, "auto");
  const ends = lineEndpoints(followed);
  assert.ok(Math.abs((await bend(page)) - (ends.start.x + ends.end.x) / 2) <= 1);
  await page.evaluate(() => window.playground.canvas.select(["c"]));
  await drag(page, await middle(page, handle), 50, 0);
  const bent = await bend(page);
  assert.ok(bent > (ends.start.x + ends.end.x) / 2 + points(20));
  await drag(page, await middle(page, '.pg-canvas .cx-element[data-element-id="b"]'), 30, 50);
  assert.equal(await bend(page), bent, "The bend stays where the person put it");

  // An elbow takes the bend over, and the command in the panel puts the route back.
  await page.evaluate(() => window.playground.canvas.select(["c"]));
  const fields = await openFields(page, "経路: 曲線");
  await fields.getByRole("option", { name: "折れ線" }).click();
  await settled(page);
  assert.deepEqual([connectorKind(await read(page)), await bend(page)], ["elbow", bent]);
  await fields.getByRole("option", { name: "曲線" }).click();
  await fields.getByRole("button", { name: BACK }).click();
  await settled(page);
  const back = lineEndpoints(await read(page));
  assert.ok(Math.abs((await bend(page)) - (back.start.x + back.end.x) / 2) <= 1);
  // The key goes on in the popover after the command has nothing left to do, and Escape closes it.
  await page.keyboard.press("Escape");
  assert.equal(await page.locator(".pg-fields-popover").count(), 0);
  await page.evaluate(() => window.playground.canvas.undo());
  assert.equal(await bend(page), bent);
  // A double click on the handle does the same.
  await page.locator(handle).dblclick();
  assert.equal((await read(page)).routing, "auto");
});
