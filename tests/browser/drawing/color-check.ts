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
  points,
  type ShapeElement,
  type TableElement,
} from "@ptica/extension-office/model";
import {
  chooseFillKind,
  editMaster,
  leaveMasters,
  openColor,
  panelField,
  revealProperty,
  setColorOpacity,
  settled,
} from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1300, height: 900 } });

test("color-check", async ({ context }) => {
  const url = serverURL("playground");

  const page = await context.newPage();
  const errors: string[] = [];
  page.on("pageerror", (error) => errors.push(error.message));
  await page.goto(url);
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("colors", [
      createShape("shape", "rect", createFrame(points(40), points(160), points(180), points(120))),
      createTextBox(
        "text",
        createFrame(points(40), points(40), points(400), points(80)),
        createTextBody([createParagraph([createTextRun("文字色の確認")])]),
      ),
      createTable("table", createFrame(points(300), points(160), points(300), points(180)), 2, 2),
    ]),
  );
  deck.masters = [{ id: "master", name: "色の原本", theme: deck.theme, background: deck.slides[0]!.background, elements: [] }];
  deck.masterLayouts = [{ id: "layout", masterId: "master", name: "色のレイアウト", background: deck.slides[0]!.background, elements: [] }];
  deck.slides[0]!.masterLayoutId = "layout";
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  const select = async (id: string) => page.evaluate((id) => window.playground.canvas.select(id ? [id] : []), id);
  const state = () => page.evaluate(() => window.playground.canvas.editor.deck);
  const picker = page.locator(".pg-color-picker");
  const swatch = (name: string) => picker.last().getByRole("radio", { name, exact: true });
  /** 罫線色 sets the line to draw, as PowerPoint's pen does. A border button draws it. */
  const drawBorder = async (label: string) => {
    await (await revealProperty(page.locator(`.pg-inspector [aria-label="罫線の位置"] [aria-label="${label}"]`))).click();
    await settled(page);
  };
  const choose = async (field: string, color: string, scope = page.locator(".pg-inspector").first()) => {
    await (await revealProperty(scope.getByLabel(field, { exact: true }))).click();
    await swatch(color).click();
    // The picker stays open for another color until Escape.
    await page.keyboard.press("Escape");
    await settled(page);
  };
  await select("shape");
  await choose("塗りの色", "テーマの色 アクセント 2");
  // A color chosen for a shape without a line gives it one.
  await choose("線の色", "最近使った色 アクセント 2");
  const shape = (await state()).slides[0]!.elements[0] as ShapeElement;
  assert.deepEqual(shape.fill, { kind: "solid", color: { kind: "theme", value: "accent2" } });
  assert.ok(shape.line.kind === "solid");
  assert.deepEqual(shape.line.color, { kind: "theme", value: "accent2" });
  await select("text");
  await choose("文字の色", "最近使った色 アクセント 2");
  assert.deepEqual(((await state()).slides[0]!.elements[1] as ShapeElement).text!.paragraphs[0]!.inlines[0]!.style.color, {
    kind: "theme",
    value: "accent2",
  });
  await page.locator('.pg-canvas [data-cell-id="table.r0c0"]').click();
  const cellFill = async () => ((await state()).slides[0]!.elements[2] as TableElement).cells[0]!.fill;
  /** What the color field says beside its color. */
  const shownColor = async (label: string) =>
    (await panelField(page, label)).evaluate((node) => node.parentElement!.querySelector(".pg-color-name")!.textContent);
  await openColor(page, "セルの塗りの色");
  await swatch("なし").click();
  await settled(page);
  assert.deepEqual(await cellFill(), { kind: "none" });
  assert.equal(await shownColor("セルの塗りの色"), "なし");
  assert.ok(await picker.getByLabel("不透明度(%)", { exact: true }).isDisabled(), "there is no opacity without a color");
  await page.keyboard.press("Escape");
  await choose("セルの塗りの色", "テーマの色 アクセント 3");
  await setColorOpacity(page, "セルの塗りの色", "25");
  assert.deepEqual(await cellFill(), { kind: "solid", color: { kind: "theme", value: "accent3", alpha: 25000 } });
  const leftBorder = async () => ((await state()).slides[0]!.elements[2] as TableElement).cells[0]!.borders.left;
  const tableBorder = await leftBorder();
  await setColorOpacity(page, "罫線の色", "50");
  assert.deepEqual(await leftBorder(), tableBorder, "changing the pen changes no border");
  await drawBorder("左");
  const cellBorder = await leftBorder();
  assert.ok(cellBorder.kind === "solid" && cellBorder.color.alpha === 50000);
  // The opacity of cells with different colors changes on its own, and each keeps its color.
  await page.locator('.pg-canvas [data-cell-id="table.r0c1"]').click();
  await choose("セルの塗りの色", "テーマの色 アクセント 5");
  const firstCell = (await page.locator('.pg-canvas [data-cell-id="table.r0c0"]').boundingBox())!;
  const secondCell = (await page.locator('.pg-canvas [data-cell-id="table.r0c1"]').boundingBox())!;
  await page.mouse.move(firstCell.x + 20, firstCell.y + 20);
  await page.mouse.down();
  await page.mouse.move(secondCell.x + 20, secondCell.y + 20, { steps: 8 });
  await page.mouse.up();
  await setColorOpacity(page, "セルの塗りの色", "40");
  const rangeCells = ((await state()).slides[0]!.elements[2] as TableElement).cells;
  assert.deepEqual(
    rangeCells.slice(0, 2).map((item) => item.fill),
    [
      { kind: "solid", color: { kind: "theme", value: "accent3", alpha: 40000 } },
      { kind: "solid", color: { kind: "theme", value: "accent5", alpha: 40000 } },
    ],
  );
  // A color keeps the opacity of each cell.
  await setColorOpacity(page, "セルの塗りの色", "60");
  await page.locator('.pg-canvas [data-cell-id="table.r0c1"]').click();
  await setColorOpacity(page, "セルの塗りの色", "30");
  await page.mouse.move(firstCell.x + 20, firstCell.y + 20);
  await page.mouse.down();
  await page.mouse.move(secondCell.x + 20, secondCell.y + 20, { steps: 8 });
  await page.mouse.up();
  await choose("セルの塗りの色", "テーマの色 アクセント 3");
  assert.deepEqual(
    ((await state()).slides[0]!.elements[2] as TableElement).cells.slice(0, 2).map((item) => item.fill),
    [
      { kind: "solid", color: { kind: "theme", value: "accent3", alpha: 60000 } },
      { kind: "solid", color: { kind: "theme", value: "accent3", alpha: 30000 } },
    ],
  );
  await setColorOpacity(page, "セルの塗りの色", "100");
  await choose("罫線の色", "テーマの色 アクセント 4");
  await drawBorder("左");
  const cell = ((await state()).slides[0]!.elements[2] as TableElement).cells[0]!;
  assert.deepEqual(cell.fill, { kind: "solid", color: { kind: "theme", value: "accent3" } });
  assert.ok(cell.borders.left.kind === "solid");
  assert.deepEqual(cell.borders.left.color, { kind: "theme", value: "accent4", alpha: 50000 }, "choosing a color keeps the pen's opacity");
  await select("");
  await choose("背景の色", "テーマの色 淡色 2");
  assert.deepEqual((await state()).slides[0]!.background, { kind: "solid", color: { kind: "theme", value: "lt2" } });
  await editMaster(page);
  await choose("アクセント 2", "テーマの色 アクセント 6");
  await leaveMasters(page);
  assert.equal((await state()).masters![0]!.theme!.colors.accent2, deck.theme.colors.accent6);
  assert.deepEqual(((await state()).slides[0]!.elements[0] as ShapeElement).fill, {
    kind: "solid",
    color: { kind: "theme", value: "accent2" },
  });
  await select("shape");
  const before = await state();
  await (await openColor(page, "塗りの色")).getByLabel("色コード", { exact: true }).fill("#123abc");
  await page.keyboard.press("Enter");
  assert.equal(await page.evaluate(() => document.activeElement?.getAttribute("aria-label")), "色コード", "Enter keeps the focus");
  await settled(page);
  assert.deepEqual(((await state()).slides[0]!.elements[0] as ShapeElement).fill, {
    kind: "solid",
    color: { kind: "rgb", value: "123ABC" },
  });
  await page.keyboard.press("Escape");
  await page.evaluate(() => window.playground.canvas.undo());
  assert.deepEqual(await state(), before);
  await (await panelField(page, "塗りの色")).focus();
  await page.keyboard.press("ArrowDown");
  await swatch("最近使った色 #123ABC").waitFor();
  await page.screenshot({ path: "out/color-picker.png" });
  // The slide follows the drag of the opacity while the picker stays open, and one undo takes it back.
  const alphaOf = async () => {
    const fill = ((await state()).slides[0]!.elements[0] as ShapeElement).fill;
    assert.ok(fill.kind === "solid");
    return fill.color.alpha;
  };
  const alphaBefore = await alphaOf();
  const slider = picker.getByRole("slider", { name: "不透明度", exact: true });
  const box = (await slider.boundingBox())!;
  await page.mouse.move(box.x + box.width * 0.9, box.y + box.height / 2);
  await page.mouse.down();
  await page.mouse.move(box.x + box.width * 0.6, box.y + box.height / 2, { steps: 5 });
  await page.waitForFunction(() => {
    const shape = window.playground.canvas.editor.deck.slides[0]!.elements[0] as ShapeElement;
    return shape.fill.kind === "solid" && (shape.fill.color.alpha ?? 100000) < 90000;
  });
  await page.mouse.move(box.x + box.width * 0.5, box.y + box.height / 2, { steps: 5 });
  await page.mouse.up();
  assert.ok(await picker.isVisible(), "a change of the opacity does not close the picker");
  const alphaAfter = await alphaOf();
  assert.ok(alphaAfter !== undefined && alphaAfter > 40000 && alphaAfter < 60000);
  await page.screenshot({ path: "out/color-picker-alpha.png" });
  await page.keyboard.press("Escape");
  await page.evaluate(() => window.playground.canvas.undo());
  assert.equal(await alphaOf(), alphaBefore);
  await page.evaluate(() => window.playground.canvas.redo());
  assert.equal(await alphaOf(), alphaAfter);
  await page.evaluate(() => window.playground.canvas.undo());
  await settled(page);
  assert.equal(await page.getByRole("dialog").count(), 0);
  assert.deepEqual(await state(), before);
  await page.evaluate(async () => {
    const ui = window.playground;
    await ui.open(ui.save());
  });
  assert.deepEqual(await state(), before);
  await select("shape");
  await (await panelField(page, "塗りの色")).click();
  await swatch("最近使った色 #123ABC").waitFor();
  await page.keyboard.press("Escape");
  await choose("塗りの色", "テーマの色 アクセント 1・明るさ +40%");
  const tone = ((await state()).slides[0]!.elements[0] as ShapeElement).fill;
  assert.deepEqual(tone, {
    kind: "solid",
    color: {
      kind: "theme",
      value: "accent1",
      transforms: [
        { kind: "lumMod", value: 60000 },
        { kind: "lumOff", value: 40000 },
      ],
    },
  });
  const beforeColor = await page.locator('.pg-canvas [data-element-id="shape"] svg > path').first().getAttribute("fill");
  await select("");
  await editMaster(page);
  await choose("アクセント 1", "テーマの色 アクセント 3");
  await leaveMasters(page);
  const afterColor = await page.locator('.pg-canvas [data-element-id="shape"] svg > path').first().getAttribute("fill");
  assert.notEqual(afterColor, beforeColor);
  assert.deepEqual(((await state()).slides[0]!.elements[0] as ShapeElement).fill, tone);
  await page.evaluate(async () => {
    const ui = window.playground;
    await ui.open(ui.save());
  });
  await select("shape");
  await (await panelField(page, "塗りの色")).click();
  await swatch("最近使った色 アクセント 1・明るさ +40%").waitFor();
  const swatches = await picker
    .locator(".pg-theme-samples [role=radio]")
    .evaluateAll((nodes) => nodes.map((node) => node.getBoundingClientRect()).map(({ left, right }) => ({ left, right })));
  for (let i = 1; i < 10; i++) assert.ok(swatches[i]!.left >= swatches[i - 1]!.right, "the shades do not overlap");
  await page.screenshot({ path: "out/color-picker.png" });
  await page.keyboard.press("Escape");
  await chooseFillKind(page, "塗りの色", "グラデーション");
  const stop = (name: string) => picker.first().getByRole("slider", { name, exact: true });
  /** Chooses a color for the selected stop. Its popover returns to that of the fill. */
  const chooseStop = async (color: string) => {
    await picker.first().getByLabel("分岐点の色", { exact: true }).click();
    assert.equal(await picker.count(), 2);
    await swatch(color).click();
    await page.keyboard.press("Escape");
    await settled(page);
    assert.equal(await picker.count(), 1, "Escape closes only the inner popover");
  };
  await page.locator(".pg-gradient-stop").nth(1).focus();
  await chooseStop("テーマの色 アクセント 2");
  const angle = picker.getByLabel("グラデーションの角度(度)", { exact: true });
  await angle.fill("45");
  await angle.press("Tab");
  await page.locator(".pg-gradient-stop").first().focus();
  const stopAlpha = picker.getByLabel("分岐点の不透明度(%)", { exact: true });
  await stopAlpha.fill("50");
  await stopAlpha.press("Enter");
  await settled(page);
  // A press in the middle of the bar adds a stop of the color there, and selects it.
  await page.locator(".pg-gradient-track").click();
  const added = picker.getByLabel("分岐点の位置(%)", { exact: true });
  assert.equal(await added.inputValue(), "50");
  // The shape follows the drag of a stop, and one undo takes it back.
  const track = (await page.locator(".pg-gradient-track").boundingBox())!;
  const handle = (await stop("選択中の分岐点").boundingBox())!;
  const positions = async () => {
    const fill = ((await state()).slides[0]!.elements[0] as ShapeElement).fill;
    assert.ok(fill.kind === "gradient");
    return fill.stops.map((item) => item.position);
  };
  await page.mouse.move(handle.x + handle.width / 2, handle.y + handle.height / 2);
  await page.mouse.down();
  await page.mouse.move(track.x + track.width * 0.8, handle.y, { steps: 5 });
  await page.waitForFunction(() => {
    const ui = window.playground;
    const shape = ui.canvas.editor.deck.slides[0]!.elements[0] as ShapeElement;
    return shape.fill.kind === "gradient" && shape.fill.stops[1]!.position === 80000;
  });
  assert.equal(await page.locator(".pg-gradient-stop").count(), 3, "the picker does not draw itself again during the drag");
  await page.mouse.move(track.x + track.width * 0.3, handle.y, { steps: 5 });
  await page.mouse.up();
  assert.deepEqual(await positions(), [0, 30000, 100000]);
  assert.equal(await stop("選択中の分岐点").getAttribute("aria-valuenow"), "30", "the same stop stays selected");
  await page.evaluate(() => window.playground.canvas.undo());
  assert.deepEqual(await positions(), [0, 50000, 100000]);
  await page.evaluate(() => window.playground.canvas.redo());
  assert.deepEqual(await positions(), [0, 30000, 100000]);
  // Escape during a drag puts the stop back, and leaves nothing to redo.
  await settled(page);
  const again = (await stop("選択中の分岐点").boundingBox())!;
  await page.mouse.move(again.x + again.width / 2, again.y + again.height / 2);
  await page.mouse.down();
  await page.mouse.move(track.x + track.width * 0.6, handle.y, { steps: 5 });
  await settled(page);
  assert.notDeepEqual(await positions(), [0, 30000, 100000]);
  await page.keyboard.press("Escape");
  await page.mouse.up();
  await settled(page);
  assert.deepEqual(await positions(), [0, 30000, 100000]);
  assert.equal(await page.evaluate(() => window.playground.canvas.editor.canRedo), false);
  assert.equal(await picker.count(), 1, "Escape ends the drag, not the picker");
  // The focus stays on the stop, so the arrow keys go on. The shape does not move.
  await stop("選択中の分岐点").focus();
  await page.keyboard.press("ArrowRight");
  await page.waitForFunction(() => document.activeElement?.getAttribute("aria-label") === "選択中の分岐点");
  await page.keyboard.press("ArrowLeft");
  await page.waitForFunction(() => document.activeElement?.getAttribute("aria-valuenow") === "30");
  const gradient = ((await state()).slides[0]!.elements[0] as ShapeElement).fill;
  assert.ok(gradient.kind === "gradient");
  assert.equal(gradient.angle, 2700000);
  assert.deepEqual(
    gradient.stops.map((stop) => stop.position),
    [0, 30000, 100000],
  );
  assert.equal(gradient.stops[0]!.color.alpha, 50000);
  assert.deepEqual(gradient.stops[2]!.color, { kind: "theme", value: "accent2" });
  assert.equal(await page.locator('.pg-canvas [data-element-id="shape"] linearGradient stop').count(), 3);
  await page.screenshot({ path: "out/gradient-fill.png" });
  await page.keyboard.press("Escape");
  await page.evaluate(async () => {
    const ui = window.playground;
    await ui.open(ui.save());
  });
  assert.deepEqual(((await state()).slides[0]!.elements[0] as ShapeElement).fill, gradient);
  // With several gradients, the drag of a stop moves the stop of the same place in each, and each keeps its colors.
  const multi = createEmptyDeck();
  const stopsOf = (middle: number, value: string) => ({
    kind: "gradient" as const,
    angle: 0,
    scaled: false,
    stops: [
      { position: 0, color: { kind: "rgb" as const, value: "000000" } },
      { position: middle, color: { kind: "rgb" as const, value } },
      { position: 100000, color: { kind: "rgb" as const, value: "FFFFFF" } },
    ],
  });
  multi.slides.push(
    createSlide("multi", [
      createShape("left", "rect", createFrame(points(40), points(40), points(120), points(120)), { fill: stopsOf(50000, "FF0000") }),
      createShape("right", "rect", createFrame(points(200), points(40), points(120), points(120)), { fill: stopsOf(30000, "0000FF") }),
    ]),
  );
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), multi);
  await page.evaluate(() => window.playground.canvas.select(["left", "right"]));
  await settled(page);
  await openColor(page, "塗りの色");
  const multiTrack = (await page.locator(".pg-gradient-track").boundingBox())!;
  const multiHandle = (await page.locator(".pg-gradient-stop").nth(1).boundingBox())!;
  await page.mouse.move(multiHandle.x + multiHandle.width / 2, multiHandle.y + multiHandle.height / 2);
  await page.mouse.down();
  await page.mouse.move(multiTrack.x + multiTrack.width * 0.6, multiHandle.y, { steps: 4 });
  await page.mouse.move(multiTrack.x + multiTrack.width * 0.8, multiHandle.y, { steps: 4 });
  await page.mouse.up();
  await settled(page);
  const middles = async () =>
    ((await state()).slides[0]!.elements as ShapeElement[]).map((shape) => {
      assert.ok(shape.fill.kind === "gradient");
      return [shape.fill.stops[1]!.position, shape.fill.stops[1]!.color];
    });
  assert.deepEqual(await middles(), [
    [80000, { kind: "rgb", value: "FF0000" }],
    [80000, { kind: "rgb", value: "0000FF" }],
  ]);
  await page.evaluate(() => window.playground.canvas.undo());
  assert.deepEqual(await middles(), [
    [50000, { kind: "rgb", value: "FF0000" }],
    [30000, { kind: "rgb", value: "0000FF" }],
  ]);
  assert.deepEqual(errors, []);
});

test("the popover of a color leaves its field in view, takes one Tab for each group, and makes a color", async ({ page }) => {
  await page.goto(serverURL("playground"));
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createShape("shape", "rect", createFrame(points(40), points(160), points(180), points(120)))]));
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  await page.evaluate(() => window.playground.canvas.select(["shape"]));
  const picker = page.locator(".pg-color-picker");
  /** The group of swatches that has the focus, and the swatch. */
  const focused = () =>
    page.evaluate(() => {
      const at = document.activeElement;
      return [at?.closest('[role="radiogroup"]')?.getAttribute("aria-label"), at?.getAttribute("aria-label") ?? at?.textContent];
    });

  for (const field of [await panelField(page, "塗りの色"), page.locator(".pg-bubble").getByRole("button", { name: /^塗り/ })]) {
    await field.click();
    await settled(page);
    const [own, shown] = [(await field.boundingBox())!, (await picker.boundingBox())!];
    const apart =
      own.x + own.width <= shown.x || shown.x + shown.width <= own.x || own.y + own.height <= shown.y || shown.y + shown.height <= own.y;
    assert.ok(apart, `The popover covers the field that it changes: ${JSON.stringify([own, shown])}`);
    await page.keyboard.press("Escape");
  }

  await openColor(page, "塗りの色");
  await picker.getByRole("radio", { name: "テーマの色 アクセント 1", exact: true }).focus();
  await page.keyboard.press("ArrowRight");
  assert.deepEqual(await focused(), ["テーマの色", "テーマの色 アクセント 2"]);
  await page.keyboard.press("ArrowDown");
  assert.match((await focused())[1]!, /^テーマの色 アクセント 2・/);
  await page.keyboard.press("Tab");
  assert.deepEqual(await focused(), [undefined, "ほかの色を作る"]);

  await page.keyboard.press("Enter");
  await settled(page);
  const area = (await picker.getByRole("slider", { name: "鮮やかさと明るさ" }).boundingBox())!;
  await page.mouse.click(area.x + area.width * 0.8, area.y + area.height * 0.2);
  await settled(page);
  const fill = () =>
    page.evaluate(() => {
      const { fill } = window.playground.canvas.editor.deck.slides[0]!.elements[0] as ShapeElement;
      return fill.kind === "solid" && fill.color.kind === "rgb" ? fill.color.value : undefined;
    });
  const made = await fill();
  assert.ok(made, "A press in the area gives the shape the color");
  await page.keyboard.press("Escape");
  await openColor(page, "塗りの色");
  await picker.getByRole("slider", { name: "鮮やかさと明るさ" }).waitFor();
  await picker.getByRole("radio", { name: `最近使った色 #${made}`, exact: true }).waitFor();
});
