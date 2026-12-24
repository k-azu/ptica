// What a person sees and gets while an element moves, changes its size or turns: the numbers near the pointer, the equal
// distances, the keys held, and that a plain move only composites.
import assert from "node:assert/strict";
import { createDeck, createFrame, createShape, createSlide, points } from "@ptica/extension-office/model";
import type { Page } from "playwright";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1600, height: 1000 } });

const box = (id: string, x: number, y: number) => createShape(id, "rect", createFrame(points(x), points(y), points(100), points(60)));

/** The left and top of the elements on the slide, in points. */
const places = (page: Page) =>
  page.evaluate(() =>
    window.playground.canvas.editor.deck.slides[0]!.elements.map(({ frame }) => [frame.x / 12700, frame.y / 12700].map(Math.round)),
  );
const value = (page: Page) => page.locator(".pg-drag-value").textContent();

test("moving-check", async ({ page }) => {
  const errors: string[] = [];
  page.on("pageerror", (error) => errors.push(error.message));
  await page.goto(serverURL("playground"));
  const deck = createDeck();
  deck.slides.push(createSlide("s", [box("a", 100, 100), box("b", 320, 300), box("c", 640, 100)]));
  await page.evaluate((deck) => {
    window.playground.replaceDocument(deck, {});
    window.playground.canvas.view.setZoom(1);
  }, deck);
  const slide = (await page.locator(".pg-canvas").boundingBox())!;
  /** Pixels of the screen for a point of the slide. */
  const unit = slide.width / 960;
  const at = (x: number, y: number) => [slide.x + x * unit, slide.y + y * unit] as const;

  await test.step("snaps to the middle between two neighbors and tells the distances and the position", async () => {
    await page.mouse.move(...at(370, 330));
    await page.mouse.down();
    await page.mouse.move(...at(400, 200), { steps: 3 });
    await page.mouse.move(...at(422, 131), { steps: 3 });
    // 440 points lie between a and c, so 170 on either side of b, which is 6.0 cm.
    assert.deepEqual(await page.locator('[data-gap="x"]').allTextContents(), ["6.0 cm", "6.0 cm"]);
    assert.equal(await value(page), "X 13.1 cm\u3000Y 3.5 cm");
    const tip = (await page.locator(".pg-drag-value").boundingBox())!;
    const [x, y] = at(422, 131);
    assert.ok(tip.x > x && tip.x < x + 40 && tip.y > y && tip.y < y + 40, `The number is beside the pointer: ${JSON.stringify(tip)}`);
    // The number of a distance has the same size at every zoom, and lies between the elements.
    const gap = (await page.locator(".pg-gap-size").first().boundingBox())!;
    assert.equal(Math.round(gap.height), 16);
    await page.mouse.up();
    assert.deepEqual(await places(page), [
      [100, 100],
      [370, 100],
      [640, 100],
    ]);
    assert.equal(await page.locator(".pg-drag-value, [data-gap], .pg-guide").count(), 0);
  });

  await test.step("keeps the whole number in view at the edges", async () => {
    const view = (await page.locator(".pg-stage").boundingBox())!;
    await page.mouse.move(...at(420, 130));
    await page.mouse.down();
    for (const [x, y] of [
      [view.x + view.width - 4, view.y + 40],
      [view.x + view.width - 4, view.y + view.height - 4],
      [view.x + 4, view.y + view.height - 4],
    ] as const) {
      await page.mouse.move(x, y, { steps: 3 });
      const tip = (await page.locator(".pg-drag-value").boundingBox())!;
      assert.ok(tip.x >= view.x && tip.x + tip.width <= view.x + view.width + 0.5, `${JSON.stringify(tip)} at ${x}, ${y}`);
      assert.ok(
        tip.y + tip.height <= view.y + view.height && (y < tip.y || y > tip.y + tip.height),
        `${JSON.stringify(tip)} at ${x}, ${y}`,
      );
    }
    await page.keyboard.press("Escape");
    await page.mouse.up();
  });

  await test.step("only composites while elements move, also as copies", async () => {
    for (const copy of [false, true]) {
      await page.mouse.move(...at(420, 130));
      if (copy) await page.keyboard.down("Control");
      await page.mouse.down();
      await page.mouse.move(...at(430, 200), { steps: 4 });
      const left = () =>
        page.evaluate(() => [...document.querySelectorAll<HTMLElement>(".pg-canvas .cx-element")].map((e) => e.style.left));
      const before = await left();
      await page.mouse.move(...at(470, 260), { steps: 8 });
      assert.deepEqual(await left(), before, "The elements keep their place in the layout");
      assert.equal(await page.locator(".pg-canvas .cx-element").evaluateAll((all) => all.filter((e) => e.style.translate).length), 1);
      assert.equal(before.length, copy ? 4 : 3);
      await page.keyboard.press("Escape");
      if (copy) await page.keyboard.up("Control");
      await page.mouse.up();
    }
    assert.equal((await places(page)).length, 3);
  });

  await test.step("places a copy with Ctrl, which one undo takes away", async () => {
    await page.mouse.move(...at(420, 130));
    await page.mouse.down();
    await page.mouse.move(...at(430, 380), { steps: 5 });
    await page.keyboard.down("Alt");
    await page.keyboard.down("Control");
    await page.mouse.up();
    await page.keyboard.up("Control");
    await page.keyboard.up("Alt");
    assert.deepEqual((await places(page)).slice(1), [
      [370, 100],
      [640, 100],
      [380, 350],
    ]);
    assert.deepEqual(
      await page.evaluate(() => {
        const { state, editor } = window.playground.canvas;
        return state.selection[0] === editor.deck.slides[0]!.elements[3]!.id;
      }),
      true,
    );
    await page.keyboard.press("Control+z");
    assert.equal((await places(page)).length, 3);
  });

  await test.step("keeps the ratio and turns in steps of 15 degrees with Shift", async () => {
    await page.evaluate(() => window.playground.canvas.select(["b"]));
    const handle = async (id: string) => {
      const { x, y, width, height } = (await page.locator(`.pg-overlay [data-handle="${id}"] > .cx-mark`).boundingBox())!;
      return [x + width / 2, y + height / 2] as const;
    };
    const corner = await handle("shape:se");
    await page.mouse.move(...corner);
    await page.mouse.down();
    await page.mouse.move(corner[0] + 50 * unit, corner[1] + 3, { steps: 4 });
    await page.keyboard.down("Shift");
    assert.match((await value(page))!, /^W [\d.]+ cm\u3000H [\d.]+ cm$/);
    await page.mouse.up();
    await page.keyboard.up("Shift");
    const frame = () => page.evaluate(() => window.playground.canvas.editor.deck.slides[0]!.elements[1]!.frame);
    const { cx, cy } = await frame();
    assert.ok(cx > points(110) && Math.abs(cx / cy - 100 / 60) < 0.001, `${cx} by ${cy}`);
    const turn = await handle("rotate");
    await page.keyboard.down("Shift");
    await page.mouse.move(...turn);
    await page.mouse.down();
    await page.mouse.move(turn[0] + 40, turn[1] + 25, { steps: 4 });
    const angle = Number((await value(page))!.replace("°", ""));
    assert.ok(angle > 0 && angle % 15 === 0, `${angle}`);
    await page.mouse.up();
    await page.keyboard.up("Shift");
    assert.equal((await frame()).rot, angle * 60000);
  });
  assert.deepEqual(errors, []);
});
