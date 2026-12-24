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
import { openMasterEditor, panelField, revealProperty, setColorOpacity } from "../../playwright/editor-controls.ts";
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
  const nextFrames = () =>
    page.evaluate(() => new Promise<void>((resolve) => requestAnimationFrame(() => requestAnimationFrame(() => resolve()))));
  /** 罫線色 sets the line to draw, as PowerPoint's pen does. A border button draws it. */
  const drawBorder = async (label: string) => {
    await (await revealProperty(page.locator(`.pg-inspector [aria-label="罫線の位置"] [aria-label="${label}"]`))).click();
    await nextFrames();
  };
  const choose = async (field: string, color: string, scope = page.locator(".pg-inspector").first()) => {
    await (await revealProperty(scope.getByLabel(field, { exact: true }))).click();
    await page.getByRole("button", { name: color, exact: true }).click();
    // The picker stays open for another color until Escape.
    await page.keyboard.press("Escape");
    await page.evaluate(() => new Promise<void>((resolve) => requestAnimationFrame(() => requestAnimationFrame(() => resolve()))));
  };
  await select("shape");
  await choose("塗りの色", "テーマ色 アクセント 2");
  // 線のない図形では、見出しの＋で線を追加してから色を選ぶ。
  if (await page.getByLabel("線を追加", { exact: true }).count()) await (await panelField(page, "線を追加")).click();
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
  await (await panelField(page, "セルの塗りの色")).click();
  await page.locator(".pg-color-none").click();
  await page.evaluate(() => new Promise<void>((resolve) => requestAnimationFrame(() => requestAnimationFrame(() => resolve()))));
  assert.deepEqual(await cellFill(), { kind: "none" });
  // biome-ignore lint/performance/useDomNodeTextContent: Playwright's Locator.innerText, which reads the text as rendered.
  assert.equal(await (await panelField(page, "セルの塗りの色")).locator("..").locator(".pg-color-code").innerText(), "塗りなし");
  assert.ok(
    await page.locator(".pg-color-picker").getByLabel("不透明度(%)", { exact: true }).isDisabled(),
    "色なしの間は不透明度を変えられない",
  );
  await page.keyboard.press("Escape");
  await choose("セルの塗りの色", "テーマ色 アクセント 3");
  await setColorOpacity(page, "セルの塗りの色", "25");
  assert.deepEqual(await cellFill(), { kind: "solid", color: { kind: "theme", value: "accent3", alpha: 25000 } });
  const leftBorder = async () => ((await state()).slides[0]!.elements[2] as TableElement).cells[0]!.borders.left;
  const tableBorder = await leftBorder();
  await setColorOpacity(page, "罫線の色", "50");
  assert.deepEqual(await leftBorder(), tableBorder, "changing the pen changes no border");
  await drawBorder("左罫線");
  const cellBorder = await leftBorder();
  assert.ok(cellBorder.kind === "solid" && cellBorder.color.alpha === 50000);
  // 色の違うセルをまとめて選んでも、不透明度だけを変えて色はセルごとに保つ。
  await page.locator('.pg-canvas [data-cell-id="table.r0c1"]').click();
  await choose("セルの塗りの色", "テーマ色 アクセント 5");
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
  // 色を選んでも、太さを変えても、変えていない項目はセルごとに保つ。
  await setColorOpacity(page, "セルの塗りの色", "60");
  await page.locator('.pg-canvas [data-cell-id="table.r0c1"]').click();
  await setColorOpacity(page, "セルの塗りの色", "30");
  await page.mouse.move(firstCell.x + 20, firstCell.y + 20);
  await page.mouse.down();
  await page.mouse.move(secondCell.x + 20, secondCell.y + 20, { steps: 8 });
  await page.mouse.up();
  await choose("セルの塗りの色", "テーマ色 アクセント 3");
  assert.deepEqual(
    ((await state()).slides[0]!.elements[2] as TableElement).cells.slice(0, 2).map((item) => item.fill),
    [
      { kind: "solid", color: { kind: "theme", value: "accent3", alpha: 60000 } },
      { kind: "solid", color: { kind: "theme", value: "accent3", alpha: 30000 } },
    ],
  );
  await setColorOpacity(page, "セルの塗りの色", "100");
  await choose("罫線の色", "テーマ色 アクセント 4");
  await drawBorder("左罫線");
  const cell = ((await state()).slides[0]!.elements[2] as TableElement).cells[0]!;
  assert.deepEqual(cell.fill, { kind: "solid", color: { kind: "theme", value: "accent3" } });
  assert.ok(cell.borders.left.kind === "solid");
  assert.deepEqual(cell.borders.left.color, { kind: "theme", value: "accent4", alpha: 50000 }, "choosing a color keeps the pen's opacity");
  await select("");
  await choose("背景の色", "テーマ色 淡色 2");
  assert.deepEqual((await state()).slides[0]!.background, { kind: "solid", color: { kind: "theme", value: "lt2" } });
  await openMasterEditor(page);
  // 原本編集の配色は、範囲の階層の「テーマ」で開く。
  await page.getByRole("dialog").locator('.pg-scope-bar button[data-scope="document"]').click();
  await choose("アクセント 2", "テーマ色 アクセント 6", page.getByRole("dialog"));
  await page.getByRole("button", { name: "変更を保存して終了", exact: true }).click();
  assert.equal((await state()).masters![0]!.theme!.colors.accent2, deck.theme.colors.accent6);
  assert.deepEqual(((await state()).slides[0]!.elements[0] as ShapeElement).fill, {
    kind: "solid",
    color: { kind: "theme", value: "accent2" },
  });
  await select("shape");
  const before = await state();
  await (await panelField(page, "塗りの色")).click();
  await (await panelField(page, "その他の色")).fill("#123abc");
  await page.evaluate(() => new Promise<void>((resolve) => requestAnimationFrame(() => requestAnimationFrame(() => resolve()))));
  assert.deepEqual(((await state()).slides[0]!.elements[0] as ShapeElement).fill, {
    kind: "solid",
    color: { kind: "rgb", value: "123ABC" },
  });
  await page.keyboard.press("Escape");
  await page.evaluate(() => window.playground.canvas.undo());
  assert.deepEqual(await state(), before);
  await (await panelField(page, "塗りの色")).focus();
  await page.keyboard.press("ArrowDown");
  await page.getByRole("button", { name: "最近使った色 #123ABC", exact: true }).waitFor();
  await page.screenshot({ path: "out/color-picker.png" });
  // つまみのドラッグ中はパネルを開いたままキャンバスへ反映し、閉じた後に1回のUndoで戻せる。
  const alphaOf = async () => {
    const fill = ((await state()).slides[0]!.elements[0] as ShapeElement).fill;
    assert.ok(fill.kind === "solid");
    return fill.color.alpha;
  };
  const alphaBefore = await alphaOf();
  const slider = page.locator(".pg-color-picker").getByRole("slider", { name: "不透明度", exact: true });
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
  assert.ok(await page.locator(".pg-color-picker").isVisible(), "不透明度の変更でパネルを閉じない");
  const alphaAfter = await alphaOf();
  assert.ok(alphaAfter !== undefined && alphaAfter > 40000 && alphaAfter < 60000);
  await page.screenshot({ path: "out/color-picker-alpha.png" });
  await page.keyboard.press("Escape");
  await page.evaluate(() => window.playground.canvas.undo());
  assert.equal(await alphaOf(), alphaBefore);
  await page.evaluate(() => window.playground.canvas.redo());
  assert.equal(await alphaOf(), alphaAfter);
  await page.evaluate(() => window.playground.canvas.undo());
  await page.evaluate(() => new Promise<void>((resolve) => requestAnimationFrame(() => requestAnimationFrame(() => resolve()))));
  assert.equal(await page.getByRole("dialog").count(), 0);
  assert.deepEqual(await state(), before);
  await page.evaluate(async () => {
    const ui = window.playground;
    await ui.open(ui.save());
  });
  assert.deepEqual(await state(), before);
  await select("shape");
  await (await panelField(page, "塗りの色")).click();
  await page.getByRole("button", { name: "最近使った色 #123ABC", exact: true }).waitFor();
  await page.keyboard.press("Escape");
  await choose("塗りの色", "テーマ色 アクセント 1・明るさ +40%");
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
  await openMasterEditor(page);
  // 原本編集の配色は、範囲の階層の「テーマ」で開く。
  await page.getByRole("dialog").locator('.pg-scope-bar button[data-scope="document"]').click();
  await choose("アクセント 1", "テーマ色 アクセント 3", page.getByRole("dialog"));
  await page.getByRole("button", { name: "変更を保存して終了", exact: true }).click();
  const afterColor = await page.locator('.pg-canvas [data-element-id="shape"] svg > path').first().getAttribute("fill");
  assert.notEqual(afterColor, beforeColor);
  assert.deepEqual(((await state()).slides[0]!.elements[0] as ShapeElement).fill, tone);
  await page.evaluate(async () => {
    const ui = window.playground;
    await ui.open(ui.save());
  });
  await select("shape");
  await (await panelField(page, "塗りの色")).click();
  await page.getByRole("button", { name: "最近使った色 アクセント 1・明るさ +40%", exact: true }).waitFor();
  const swatches = await page
    .locator(".pg-color-swatches")
    .first()
    .locator("button")
    .evaluateAll((nodes) =>
      nodes.map((n) => {
        const r = n.getBoundingClientRect();
        return { left: r.left, right: r.right };
      }),
    );
  for (let i = 1; i < 10; i++) assert.ok(swatches[i]!.left >= swatches[i - 1]!.right, "濃淡の色見本が重ならない");
  await page.screenshot({ path: "out/color-picker.png" });
  await page.keyboard.press("Escape");
  await (await panelField(page, "塗りの種類")).selectOption("gradient");
  const stop = (name: string) => page.getByRole("slider", { name, exact: true });
  await page.locator(".pg-gradient-stop").nth(1).focus();
  await choose("分岐点の色", "テーマ色 アクセント 2");
  const angle = await panelField(page, "グラデーションの角度(度)");
  await angle.fill("45");
  await angle.press("Tab");
  await page.locator(".pg-gradient-stop").first().focus();
  await setColorOpacity(page, "分岐点の色", "50");
  // 帯の中央を押すと、補間色の分岐点が足されて選ばれる。
  await page.locator(".pg-gradient-track").click();
  const added = await panelField(page, "分岐点の位置(%)");
  assert.equal(await added.inputValue(), "50");
  // つまみをドラッグしている間も図形は追従し、1回のUndoで戻せる。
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
  assert.equal(await page.locator(".pg-gradient-stop").count(), 3, "ドラッグ中は書式パネルを作り直さない");
  await page.mouse.move(track.x + track.width * 0.3, handle.y, { steps: 5 });
  await page.mouse.up();
  assert.deepEqual(await positions(), [0, 30000, 100000]);
  assert.equal(await stop("選択中の分岐点").getAttribute("aria-valuenow"), "30", "離した後も同じ分岐点を選んでいる");
  await page.evaluate(() => window.playground.canvas.undo());
  assert.deepEqual(await positions(), [0, 50000, 100000]);
  await page.evaluate(() => window.playground.canvas.redo());
  assert.deepEqual(await positions(), [0, 30000, 100000]);
  // フォーカスは操作の後もつまみに残り、矢印キーを続けられる。図形は動かない。
  await stop("選択中の分岐点").focus();
  await page.keyboard.press("ArrowRight");
  await page.waitForFunction(() => document.activeElement?.getAttribute("aria-label") === "選択中の分岐点");
  await page.keyboard.press("ArrowLeft");
  await page.waitForFunction(() => document.activeElement?.getAttribute("aria-valuenow") === "30");
  // 角度のダイヤルは Shift で45度刻みになり、隣の数値欄に反映する。
  const dial = await page.locator(".pg-gradient-dial").evaluate((node) => node.getBoundingClientRect().toJSON() as DOMRect);
  await page.keyboard.down("Shift");
  await page.mouse.move(dial.x + dial.width / 2, dial.y + dial.height / 2);
  await page.mouse.down();
  await page.mouse.move(dial.x + dial.width, dial.y + dial.height, { steps: 3 });
  await page.mouse.up();
  await page.keyboard.up("Shift");
  assert.equal(await (await panelField(page, "グラデーションの角度(度)")).inputValue(), "45");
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
  await page.evaluate(async () => {
    const ui = window.playground;
    await ui.open(ui.save());
  });
  assert.deepEqual(((await state()).slides[0]!.elements[0] as ShapeElement).fill, gradient);
  // 複数のグラデーションでは、分岐点のドラッグを同じ順番の分岐点へ適用し、色は要素ごとに保つ。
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
  await page.evaluate(() => new Promise<void>((resolve) => requestAnimationFrame(() => requestAnimationFrame(() => resolve()))));
  await revealProperty(page.locator(".pg-gradient-stop").nth(1));
  const multiTrack = (await page.locator(".pg-gradient-track").boundingBox())!;
  const multiHandle = (await page.locator(".pg-gradient-stop").nth(1).boundingBox())!;
  await page.mouse.move(multiHandle.x + multiHandle.width / 2, multiHandle.y + multiHandle.height / 2);
  await page.mouse.down();
  await page.mouse.move(multiTrack.x + multiTrack.width * 0.6, multiHandle.y, { steps: 4 });
  await page.mouse.move(multiTrack.x + multiTrack.width * 0.8, multiHandle.y, { steps: 4 });
  await page.mouse.up();
  await page.evaluate(() => new Promise<void>((resolve) => requestAnimationFrame(() => requestAnimationFrame(() => resolve()))));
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
  console.log("色選択: テーマ参照・任意色・Undo・保存再読込・キーボード操作・線形グラデーションの編集が合格");
});
