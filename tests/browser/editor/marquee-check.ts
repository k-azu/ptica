import assert from "node:assert/strict";
import { PNG } from "pngjs";
import { clickEditorButton, panelField } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1600, height: 1100 } });

test("marquee-check", async ({ context }) => {
  const url = serverURL("playground");

  const page = await context.newPage();
  await page.goto(url);
  await clickEditorButton(page, "スライドを追加");
  await page.locator('summary[aria-label="図形"]').click();
  await clickEditorButton(page, "四角形を挿入");
  const original = await page.evaluate(() => window.playground.canvas.editor.deck);
  for (const zoom of ["0.5", "fit", "1.5"]) {
    await (await panelField(page, "表示倍率")).selectOption(zoom);
    for (const mode of ["inside", "outside", "beyond", "reverse", "partial", "partial-reverse"]) {
      const outside = mode === "outside";
      // The bubble and the handles of a selected element can cover the point where the marquee starts.
      await page.evaluate(() => window.playground.canvas.select([]));
      const canvas = (await page.locator(".pg-canvas").boundingBox())!;
      const stage = (await page.locator(".pg-stage").boundingBox())!;
      let start = { x: canvas.x + (outside ? -12 : 12), y: canvas.y + (outside ? -12 : 12) };
      let end = {
        x: Math.min(stage.x + stage.width - 12, canvas.x + canvas.width * 0.7),
        y: Math.min(stage.y + stage.height - 12, canvas.y + canvas.height * 0.7),
      };
      if (mode === "beyond") end = { x: canvas.x + canvas.width + 36, y: canvas.y + canvas.height + 36 };
      if (mode.startsWith("partial")) {
        const element = (await page.locator(".pg-canvas .cx-element").boundingBox())!;
        end = { x: element.x + element.width / 2, y: element.y + element.height + 12 };
      }
      if (mode === "reverse" || mode === "partial-reverse") [start, end] = [end, start];
      await page.mouse.move(start.x, start.y);
      await page.mouse.down();
      await page.mouse.move(end.x, end.y, { steps: 5 });
      const box = await page.locator('[data-marquee="true"]').boundingBox();
      assert.ok(box, `枠が表示される: ${zoom} / 外側=${outside}`);
      for (const [actual, expected] of [
        [box.x, Math.min(start.x, end.x)],
        [box.y, Math.min(start.y, end.y)],
        [box.x + box.width, Math.max(start.x, end.x)],
        [box.y + box.height, Math.max(start.y, end.y)],
      ])
        assert.ok(Math.abs(actual! - expected!) < 2, `カーソルと枠が一致: ${zoom} / ${JSON.stringify({ box, start, end })}`);
      await page.mouse.up();
      assert.equal(await page.locator('[data-marquee="true"]').count(), 0);
      const selected = await page.evaluate(() => window.playground.canvas.state.selection);
      assert.equal(selected.length, mode.startsWith("partial") ? 0 : 1, "全体が入った図形だけを選択する");
    }
  }
  await page.locator(".pg-stage").evaluate((node) => {
    node.scrollLeft = 120;
    node.scrollTop = 60;
  });
  const surface = (await page.locator(".pg-stage").boundingBox())!;
  const start = { x: surface.x + 40, y: surface.y + 40 };
  const end = { x: start.x + 110, y: start.y + 90 };
  const previous = await page.evaluate(() => window.playground.canvas.state.selection);
  await page.mouse.move(start.x, start.y);
  await page.mouse.down();
  await page.mouse.move(end.x, end.y, { steps: 5 });
  const scrolled = (await page.locator('[data-marquee="true"]').boundingBox())!;
  assert.ok(
    Math.abs(scrolled.x - start.x) < 2 &&
      Math.abs(scrolled.y - start.y) < 2 &&
      Math.abs(scrolled.width - 110) < 2 &&
      Math.abs(scrolled.height - 90) < 2,
    "スクロール後も枠とカーソルが一致",
  );
  await page.keyboard.press("Escape");
  await page.mouse.up();
  assert.equal(await page.locator('[data-marquee="true"]').count(), 0);
  assert.deepEqual(await page.evaluate(() => window.playground.canvas.state.selection), previous);
  assert.deepEqual(await page.evaluate(() => window.playground.canvas.editor.deck), original);
  await (await panelField(page, "表示倍率")).selectOption("0.5");
  await page.evaluate(() => {
    const pg = window.playground;
    const el = pg.canvas.editor.deck.slides[pg.canvas.state.slideIndex]!.elements[0]!;
    pg.canvas.editor.transact({
      operations: [
        { type: "setElementProps", elementId: el.id, props: { frame: { ...el.frame, x: -1000000, y: 200000, cx: 600000, cy: 600000 } } },
      ],
    });
    pg.canvas.select([]);
  });
  const off = page.locator(".pg-canvas .cx-element");
  await off.scrollIntoViewIfNeeded();
  const offbox = (await off.boundingBox())!;
  const hit = await page.evaluate(
    ({ x, y }) => document.elementFromPoint(x, y)?.closest<HTMLElement>("[data-element-id]")?.dataset.elementId,
    { x: offbox.x + offbox.width / 2, y: offbox.y + offbox.height / 2 },
  );
  assert.ok(hit, "スライド外の図形も表示され、クリックできる");
  await off.click();
  assert.deepEqual(await page.evaluate(() => window.playground.canvas.state.selection), [hit]);
  const picture = PNG.sync.read(
    Buffer.from(await page.evaluate(async () => Array.from(await window.playground.canvas.output.renderSlidePng()))),
  );
  assert.equal(picture.width, 1280);
  assert.ok(
    picture.data.every((v) => v === 255),
    "PNGはスライドの外側を含めず白紙になる",
  );
  console.log("選択枠: 倍率50%・fit・150%の全体包含、外側の図形表示と選択、PNGの範囲が合格");
});
