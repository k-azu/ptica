import assert from "node:assert/strict";
import { mkdirSync, writeFileSync } from "node:fs";
import {
  createEmptyDeck,
  createFrame,
  createShape,
  createSlide,
  customGeometryVertices,
  points,
  type ShapeElement,
} from "@ptica/extension-office/model";
import { exportPptx, importPptx } from "../../fixtures/office-sdk.ts";
import { clickEditorButton } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1400, height: 1000 } });

test("freeform-check", async ({ page }) => {
  const errors: string[] = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.goto(serverURL("playground"));
  await page.waitForFunction(() => !!window.playground);
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createShape("curve", "rect", createFrame(points(100), points(80), points(240), points(150)), {
        customGeometry: {
          adjustments: [],
          guides: [],
          handles: [],
          connections: [],
          rect: ["l", "t", "r", "b"],
          paths: [
            {
              w: "100",
              h: "100",
              commands: [
                ["moveTo", "0", "100"],
                ["cubicBezTo", "20", "20", "80", "20", "100", "100"],
              ],
            },
          ],
        },
      }),
    ]),
  );
  await page.evaluate((deck) => {
    const ui = window.playground;
    ui.replaceDocument(deck, {});
    ui.canvas.select(["curve"]);
  }, deck);
  await clickEditorButton(page, "点を編集");
  const state = () => page.evaluate(() => window.playground.canvas.editor.drawingDeck());
  const before = await state();
  await page.getByRole("button", { name: "点 1", exact: true }).click();
  const control = page.locator('[data-handle="adjust:1"]');
  const bounds = await control.boundingBox();
  const shapeBounds = await page.locator('.pg-canvas .cx-slide [data-element-id="curve"]').boundingBox();
  assert.ok(bounds && shapeBounds);
  const initial = customGeometryVertices(before.slides[0]!.elements[0] as ShapeElement)[1]!;
  const x = bounds.x + bounds.width / 2,
    y = bounds.y + bounds.height / 2;
  const drag = async (cancel: boolean) => {
    await page.mouse.move(x, y);
    await page.mouse.down();
    await page.mouse.move(x + 20, y + 10, { steps: 5 });
    assert.deepEqual(await state(), before, "the document stays while the preview shows");
    if (cancel) await page.keyboard.press("Escape");
    await page.mouse.up();
  };
  await drag(true);
  // Escape gave up the drag alone.
  assert.equal(await page.evaluate(() => window.playground.canvas.state.mode.kind), "vertices");
  assert.deepEqual(await state(), before);
  await drag(false);
  const dragged = await state();
  const shape = dragged.slides[0]!.elements[0] as ShapeElement;
  const moved = customGeometryVertices(shape)[1]!;
  assert.ok(Math.abs(moved.x - initial.x - (20 * shape.frame.cx) / shapeBounds.width) <= 1);
  assert.ok(Math.abs(moved.y - initial.y - (10 * shape.frame.cy) / shapeBounds.height) <= 1);
  assert.deepEqual(shape.frame, before.slides[0]!.elements[0]!.frame);
  assert.match((await page.locator('.pg-canvas .cx-slide [data-element-id="curve"] svg path').first().getAttribute("d")) ?? "", / C /);
  await control.focus();
  await page.keyboard.press("ArrowRight");
  const keyed = await state();
  const keyPoint = customGeometryVertices(keyed.slides[0]!.elements[0] as ShapeElement)[1]!;
  assert.ok(Math.abs(keyPoint.x - moved.x - shape.frame.cx / shapeBounds.width) <= 1, "an arrow key moves it by one pixel of the screen");
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.deepEqual(await state(), dragged);
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.deepEqual(await state(), before);
  await page.getByRole("button", { name: "やり直す", exact: true }).click();
  await page.getByRole("button", { name: "やり直す", exact: true }).click();
  assert.deepEqual(await state(), keyed);
  await page.evaluate(async () => {
    const ui = window.playground;
    await ui.open(ui.save());
  });
  assert.deepEqual(await state(), keyed);
  const exported = await exportPptx(keyed);
  const imported = importPptx(exported.data);
  assert.deepEqual(exported.diagnostics, []);
  assert.deepEqual(imported.diagnostics, []);
  assert.deepEqual(
    (imported.deck.slides[0]!.elements[0] as ShapeElement).customGeometry,
    (keyed.slides[0]!.elements[0] as ShapeElement).customGeometry,
  );
  mkdirSync("out", { recursive: true });
  writeFileSync("out/freeform.pptx", exported.data);
  await page.screenshot({ path: "out/freeform.png" });
  assert.deepEqual(errors, []);
});
