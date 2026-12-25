import assert from "node:assert/strict";
import { writeFileSync } from "node:fs";
import { shapeOutline } from "@ptica/core/engine";
import { createEmptyDeck, createSlide, type ShapeElement, validateDeck } from "@ptica/extension-office/model";
import { exportPptx, importPptx, loadDocument, officeSdk } from "../../fixtures/office-sdk.ts";

import { clickEditorButton, takeTool } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1500, height: 1100 } });
test("freeform-insert-check", async ({ page }) => {
  const errors: string[] = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.goto(serverURL("playground"));
  await page.waitForFunction(() => !!window.playground);
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  const state = () => page.evaluate(() => window.playground.canvas.editor.drawingDeck());
  const before = await state();
  await takeTool(page, "図形");
  await page.getByRole("button", { name: "自由曲線を描く", exact: true }).click();
  const box = (await page.locator(".pg-canvas").boundingBox())!;
  await page.mouse.click(box.x + 100, box.y + 180);
  await page.keyboard.press("Escape");
  assert.deepEqual(await state(), before);
  await takeTool(page, "図形");
  await page.getByRole("button", { name: "自由曲線を描く", exact: true }).click();
  await page.mouse.move(box.x + 100, box.y + 220);
  await page.mouse.down();
  await page.mouse.move(box.x + 150, box.y + 160);
  await page.mouse.up();
  // A press beside the slide, or on what does not start another tool, leaves the points.
  await page.mouse.click(box.x - 20, box.y + 220);
  await page.locator(".pg-inspector").click({ position: { x: 5, y: 400 } });
  assert.equal(await page.locator(".pg-freeform-preview circle").count(), 2, "the point and the pointer");
  await page.mouse.click(box.x + 350, box.y + 220);
  assert.deepEqual(await state(), before);
  await page.keyboard.press("Enter");
  const made = await state(),
    shape = made.slides[0]!.elements[0] as ShapeElement;
  assert.ok(shape.customGeometry);
  assert.match(shapeOutline(shape).paths[0]!.d, / C /);
  assert.deepEqual(validateDeck(made), []);
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.deepEqual(await state(), before);
  await page.getByRole("button", { name: "やり直す", exact: true }).click();
  assert.deepEqual(await state(), made);
  const hit = await page
    .locator(".pg-canvas .cx-element svg path")
    .first()
    .evaluate((node) => {
      const path = node as SVGPathElement,
        point = path.getPointAtLength(path.getTotalLength() / 2);
      const screen = new DOMPoint(point.x, point.y).matrixTransform(path.getScreenCTM()!);
      return { x: screen.x, y: screen.y };
    });
  await page.mouse.click(hit.x, hit.y);
  await clickEditorButton(page, "点を編集");
  assert.ok(await page.locator('[data-handle^="adjust:"]').count());
  await page.keyboard.press("Escape");
  assert.deepEqual(loadDocument(officeSdk.saveDocument(made, {})).deck, made);
  const output = await exportPptx(made),
    back = importPptx(output.data);
  const again = back.deck.slides[0]!.elements[0] as ShapeElement;
  assert.equal(shapeOutline(again).paths[0]!.d, shapeOutline(shape).paths[0]!.d);
  writeFileSync("out/freeform-created.pptx", output.data);
  // In an empty document, the keys alone make a closed path, and one undo takes it back with its slide.
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), createEmptyDeck());
  const empty = await state();
  await takeTool(page, "図形");
  await page.getByRole("button", { name: "自由曲線を描く", exact: true }).click();
  await page.keyboard.press("Space");
  await page.keyboard.press("Shift+ArrowRight");
  await page.keyboard.press("Space");
  await page.keyboard.press("Shift+ArrowDown");
  await page.keyboard.press("Space");
  await page.keyboard.press("c");
  const closed = (await state()).slides[0]!.elements[0] as ShapeElement;
  assert.equal(closed.customGeometry!.paths[0]!.commands.at(-1)![0], "close");
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.deepEqual(await state(), empty);
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  await takeTool(page, "図形");
  await page.getByRole("button", { name: "自由曲線を描く", exact: true }).click();
  const area = (await page.locator(".pg-canvas").boundingBox())!;
  await page.mouse.click(area.x + 80, area.y + 160);
  await page.mouse.dblclick(area.x + 240, area.y + 260);
  assert.equal((await state()).slides[0]!.elements.length, 1, "a double click finishes the path");
  await takeTool(page, "図形");
  await page.getByRole("button", { name: "自由曲線を描く", exact: true }).click();
  await page.mouse.click(area.x + 80, area.y + 160);
  await page.mouse.click(area.x + 240, area.y + 160);
  await page.mouse.click(area.x + 240, area.y + 280);
  await page.getByRole("button", { name: "閉じて確定", exact: true }).click();
  const mouseClosed = (await state()).slides[0]!.elements.at(-1) as ShapeElement;
  assert.equal(mouseClosed.customGeometry!.paths[0]!.commands.at(-1)![0], "close");
  for (const zoom of [0.5, 2]) {
    await page.evaluate((zoom) => window.playground.canvas.view.setZoom(zoom), zoom);
    await takeTool(page, "図形");
    await page.getByRole("button", { name: "自由曲線を描く", exact: true }).click();
    const button = (await page.getByRole("button", { name: "自由曲線を取り消す", exact: true }).boundingBox())!;
    assert.ok(button.height >= 24 && button.height < 50, "the buttons keep their size on the screen at every zoom");
    await page.keyboard.press("Space");
    await page.keyboard.press("Shift+ArrowRight");
    await page.keyboard.press("Space");
    await page.keyboard.press("Enter");
    const latest = (await state()).slides[0]!.elements.at(-1)!;
    const visibleWidth = await page
      .locator(`.pg-canvas .cx-element[data-element-id="${latest.id}"]`)
      .evaluate((el) => el.getBoundingClientRect().width);
    assert.ok(Math.abs(visibleWidth - 10) < 0.2, "the keys put points 10 px of the screen apart at every zoom");
  }
  assert.deepEqual(errors, []);
});
