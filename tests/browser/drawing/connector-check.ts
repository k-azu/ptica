import assert from "node:assert/strict";
import { mkdirSync, writeFileSync } from "node:fs";
import { lineConnectionSites } from "@ptica/core/engine";
import { connectorPathPoints, lineEndpoints } from "@ptica/extension-office/app-api";
import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createLine,
  createShape,
  createSlide,
  points,
  type ShapeElement,
} from "@ptica/extension-office/model";
import { exportPptx } from "../../fixtures/office-sdk.ts";
import { openFields, setEditorProperty } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1600, height: 1100 } });

test("connector-check", async ({ context }) => {
  const url = serverURL("playground");

  const page = await context.newPage();
  page.setDefaultTimeout(15000);
  await page.goto(url);
  const read = () => page.evaluate(() => window.playground.canvas.editor.deck);
  const select = (id: string) => page.evaluate((id) => window.playground.canvas.select([id]), id);
  const history = (action: "undo" | "redo") => page.evaluate((action) => window.playground.canvas[action](), action);
  const line = async () => (await read()).slides[0]!.elements[2] as ShapeElement;
  const examples = createEmptyDeck();
  for (const kind of ["straightConnector1", "bentConnector3", "curvedConnector3", "line", "autoConnector"] as const) {
    const geometry = kind === "autoConnector" ? "line" : kind;
    const deck = createEmptyDeck();
    deck.slides.push(
      createSlide("s", [
        createShape("a", "rect", createFrame(points(80), points(80), points(120), points(80))),
        createShape("b", "diamond", createFrame(points(650), points(300), points(120), points(100))),
        {
          ...createLine("c", { x: points(280), y: points(120) }, { x: points(520), y: points(300) }),
          geometry,
          ...(geometry === "line" ? { routing: "elbow" as const } : {}),
        },
      ]),
    );
    await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
    await select("c");
    if (kind === "autoConnector") {
      const route = await openFields(page, "経路: 折れ線");
      await route.getByRole("button", { name: "自動の通り道に戻す" }).click();
      await page.keyboard.press("Escape");
    }
    assert.equal(await page.locator('.pg-canvas [data-handle^="shape:"]').count(), 0);
    assert.equal(await page.locator('.pg-canvas [data-handle="rotate"]').count(), 0);
    assert.equal(await page.locator('.pg-canvas .pg-selection[data-element-id="c"]').count(), 0);
    assert.equal(await page.getByLabel("横幅(cm)", { exact: true }).count(), 0);
    assert.equal(await page.getByLabel("始点X(cm)", { exact: true }).count(), 1);
    // 曲線は表示倍率を変えても同じ画面距離で吸着する。
    if (geometry === "curvedConnector3") {
      await page.locator(".pg-canvas").hover({ position: { x: 500, y: 250 } });
      await page.keyboard.down("Control");
      await page.mouse.wheel(0, 150);
      await page.keyboard.up("Control");
    }
    const canvas = (await page.locator(".pg-canvas").boundingBox())!;
    const screen = (p: { x: number; y: number }) => ({
      x: canvas.x + (p.x * canvas.width) / deck.slideSize.cx,
      y: canvas.y + (p.y * canvas.width) / deck.slideSize.cx,
    });
    const empty = screen({ x: points(330), y: points(250) });
    await page.mouse.click(empty.x, empty.y);
    assert.deepEqual(await page.evaluate(() => window.playground.canvas.state.selection), [], "線の矩形内の空白では線を選択しない");
    await select("c");
    const beforeField = await read();
    await setEditorProperty(page, "始点X(cm)", "10");
    assert.equal(lineEndpoints(await line()).start.x, 3600000);
    assert.deepEqual(lineEndpoints(await line()).end, lineEndpoints(beforeField.slides[0]!.elements[2] as ShapeElement).end);
    await history("undo");
    assert.deepEqual(await read(), beforeField);
    const dragEnd = async (end: "start" | "end", p: { x: number; y: number }, alt = false) => {
      const h = (await page.locator(`[data-handle="line:${end}"]`).boundingBox())!;
      await page.mouse.move(h.x + h.width / 2, h.y + h.height / 2);
      if (alt) await page.keyboard.down("Alt");
      await page.mouse.down();
      await page.mouse.move(p.x, p.y, { steps: 8 });
    };
    for (const [end, target, side] of [
      ["start", "a", "right"],
      ["end", "b", "left"],
    ] as const) {
      const before = await read();
      const site = lineConnectionSites(before, "c").find((s) => s.elementId === target && s.side === side)!;
      const p = screen(site);
      await dragEnd(end, { x: p.x + 4, y: p.y + 2 });
      assert.deepEqual(await read(), before, "プレビュー中は文書を変更しない");
      assert.equal(await page.locator(`[data-connection-site="${target}"][data-connection-side="${side}"][data-active]`).count(), 1);
      await page.mouse.up();
      const connected = await read();
      assert.deepEqual((await line()).connections?.[end], { elementId: target, side });
      assert.deepEqual(lineEndpoints(await line())[end], { x: site.x, y: site.y });
      await history("undo");
      assert.deepEqual(await read(), before);
      await history("redo");
      assert.deepEqual(await read(), connected);
    }
    const adjust = page.locator('[data-handle="adjust:0"]');
    if (kind === "autoConnector") {
      assert.equal((await line()).routing, "auto");
      assert.equal(connectorPathPoints(await line()).length, 4);
    } else if (await adjust.count()) {
      const before = await line();
      const path = page.locator('.pg-canvas .cx-element[data-element-id="c"] path').last();
      const oldPath = await path.getAttribute("d");
      const b = (await adjust.boundingBox())!;
      await page.mouse.move(b.x + b.width / 2, b.y + b.height / 2);
      await page.mouse.down();
      await page.mouse.move(b.x + b.width / 2 + 45, b.y + b.height / 2, { steps: 6 });
      await page.mouse.up();
      const after = await line();
      assert.notDeepEqual(after.adjustments, before.adjustments);
      assert.notEqual(await path.getAttribute("d"), oldPath);
      assert.deepEqual(after.connections, before.connections);
      assert.deepEqual(lineEndpoints(after), lineEndpoints(before));
      await history("undo");
      assert.deepEqual(await line(), before);
      await history("redo");
      assert.deepEqual(await line(), after);
    }
    if (kind === "bentConnector3" || kind === "line") {
      const before = await line();
      const b = (await adjust.boundingBox())!;
      await page.mouse.move(b.x + b.width / 2, b.y + b.height / 2);
      await page.mouse.down();
      await page.mouse.move(b.x + b.width / 2, b.y + b.height / 2 + 45, { steps: 6 });
      await page.mouse.up();
      const after = await line();
      assert.equal(after.frame.rot, 5400000, "辺に沿って引くと折れる向きが変わる");
      assert.deepEqual(lineEndpoints(after), lineEndpoints(before));
      assert.deepEqual(after.connections, before.connections);
      const path = connectorPathPoints(after);
      assert.ok(Math.abs(path[1]!.y - path[2]!.y) < 1, "中央の辺が水平になる");
      await history("undo");
      assert.deepEqual(await line(), before);
      await history("redo");
      assert.deepEqual(await line(), after);
    }
    await select("b");
    const beforeMove = await read();
    const b = (await page.locator('.pg-canvas .cx-element[data-element-id="b"]').boundingBox())!;
    await page.keyboard.down("Alt");
    await page.mouse.move(b.x + b.width / 2, b.y + b.height / 2);
    await page.mouse.down();
    await page.mouse.move(b.x + b.width / 2 + 35, b.y + b.height / 2 + 25, { steps: 6 });
    await page.mouse.up();
    await page.keyboard.up("Alt");
    const moved = await read();
    assert.equal((await line()).frame.rot, (beforeMove.slides[0]!.elements[2] as ShapeElement).frame.rot);
    assert.notDeepEqual(moved.slides[0]!.elements[1]!.frame, beforeMove.slides[0]!.elements[1]!.frame);
    const destination = lineConnectionSites(moved, "c").find((p) => p.elementId === "b" && p.side === "left")!;
    assert.deepEqual(lineEndpoints(await line()).end, { x: destination.x, y: destination.y });
    await history("undo");
    assert.deepEqual(await read(), beforeMove);
    await select("c");
    const beforeDetach = await read();
    const site = lineConnectionSites(beforeDetach, "c").find((p) => p.elementId === "a" && p.side === "top")!;
    await dragEnd("start", screen(site), true);
    assert.equal(await page.locator("[data-connection-site]").count(), 0);
    await page.mouse.up();
    await page.keyboard.up("Alt");
    assert.equal((await line()).connections?.start, undefined, "Altなら接続点の上でも解除する");
    assert.deepEqual((await line()).connections?.end, { elementId: "b", side: "left" });
    await history("undo");
    assert.deepEqual(await read(), beforeDetach);
    await dragEnd("start", { x: canvas.x + 400, y: canvas.y + 40 });
    await page.mouse.up();
    assert.equal((await line()).connections?.start, undefined, "接続点から離すと解除する");
    await history("undo");
    assert.deepEqual(await read(), beforeDetach);
    await dragEnd("end", { x: canvas.x + 500, y: canvas.y + 200 });
    await page.keyboard.press("Escape");
    await page.mouse.up();
    assert.deepEqual(await read(), beforeDetach);
    const saved = await read();
    await page.evaluate(async () => {
      const pg = window.playground;
      await pg.open(pg.save());
    });
    assert.deepEqual(await read(), saved, "接続・経路調整を保存再読込で保持");
    const sample = saved.slides[0]!;
    sample.id = `s-${kind}`;
    for (const el of sample.elements) {
      el.id = `${kind}-${el.id}`;
      if (el.type === "shape" && el.connections)
        for (const end of ["start", "end"] as const) {
          const ref = el.connections[end];
          if (ref) ref.elementId = `${kind}-${ref.elementId}`;
        }
    }
    examples.slides.push(sample);
    console.log(`${kind}: 端点・経路調整・吸着・追従・Alt解除・Escape・Undo/Redoが合格`);
  }
  mkdirSync("out", { recursive: true });
  writeFileSync("out/connectors.pptx", (await exportPptx(examples)).data);
  await select("c");
  await page.screenshot({ path: "out/connectors.png", fullPage: true });
});

for (const grouped of [false, true])
  test(`黄色いハンドルの線分吸着とAlt解除（グループ=${grouped}）`, async ({ context }) => {
    const page = await context.newPage();
    await page.goto(serverURL("playground"));
    const deck = createEmptyDeck();
    deck.slides.push(
      createSlide("s", [
        createShape("c", "bentConnector3", createFrame(1000000, 1000000, 4000000, 2000000)),
        createShape("other", "bentConnector3", createFrame(2000000, 4000000, 4000000, 2000000), { adjustments: { adj1: 30000 } }),
      ]),
    );
    if (grouped)
      deck.slides[0]!.elements[1] = createGroup(
        "outer",
        [createGroup("inner", [deck.slides[0]!.elements[1]!], { rot: 10800000, flipH: true })],
        { rot: 10800000, flipH: true },
      );
    const read = () => page.evaluate(() => window.playground.canvas.editor.deck);
    for (const alt of [false, true]) {
      await page.evaluate((deck) => {
        const pg = window.playground;
        pg.replaceDocument(deck, {});
        pg.canvas.select(["c"]);
      }, deck);
      const canvas = (await page.locator(".pg-canvas").boundingBox())!;
      const handle = (await page.locator('[data-handle="adjust:0"]').boundingBox())!;
      const x = canvas.x + (3200000 * canvas.width) / deck.slideSize.cx + 4;
      if (alt) await page.keyboard.down("Alt");
      await page.mouse.move(handle.x + handle.width / 2, handle.y + handle.height / 2);
      await page.mouse.down();
      await page.mouse.move(x, handle.y + handle.height / 2, { steps: 6 });
      assert.deepEqual(await read(), deck, "プレビューは文書を変更しない");
      await page.mouse.up();
      if (alt) await page.keyboard.up("Alt");
      const shape = (await read()).slides[0]!.elements[0] as ShapeElement;
      const actual = connectorPathPoints(shape)[1]!.x;
      if (alt) assert.ok(actual > 3200000 + (2 * deck.slideSize.cx) / canvas.width, "Altでは吸着位置を越えて動く");
      else assert.equal(actual, 3200000, "相手の外接矩形ではなく、実際の辺へ吸着する");
    }
  });

test("一直線から引き出した迂回とShiftで増やす折れ点を編集・保存できる", async ({ context }) => {
  const page = await context.newPage();
  await page.goto(serverURL("playground"));
  const read = () => page.evaluate(() => window.playground.canvas.editor.deck);
  const history = (action: "undo" | "redo") => page.evaluate((action) => window.playground.canvas[action](), action);
  for (const vertical of [true, false]) {
    const deck = createEmptyDeck();
    const original: ShapeElement = {
      ...createLine("c", { x: 2000000, y: 1000000 }, { x: vertical ? 2000000 : 6000000, y: vertical ? 4000000 : 1000000 }),
      geometry: "bentConnector3",
    };
    deck.slides.push(createSlide("s", [original]));
    await page.evaluate((deck) => {
      const pg = window.playground;
      pg.replaceDocument(deck, {});
      pg.canvas.select(["c"]);
    }, deck);
    const path = page.locator('.pg-canvas .cx-element[data-element-id="c"] path').last();
    const begin = async (shift = false) => {
      const h = (await page.locator('[data-handle="adjust:0"]').boundingBox())!;
      if (shift) await page.keyboard.down("Shift");
      await page.keyboard.down("Alt");
      await page.mouse.move(h.x + h.width / 2, h.y + h.height / 2);
      await page.mouse.down();
      await page.mouse.move(h.x + h.width / 2 + (vertical ? 60 : 0), h.y + h.height / 2 + (vertical ? 0 : 60), { steps: 6 });
    };
    await begin();
    const preview = await path.getAttribute("d");
    assert.deepEqual(await read(), deck);
    await page.mouse.up();
    await page.keyboard.up("Alt");
    assert.equal(await path.getAttribute("d"), preview, "プレビューと確定した迂回の描画が同じ");
    const opened = await read(),
      shape = opened.slides[0]!.elements[0] as ShapeElement;
    assert.ok(shape.connectorPath);
    assert.deepEqual(lineEndpoints(shape), lineEndpoints(original));
    const points = connectorPathPoints(shape),
      axis = vertical ? "x" : "y";
    assert.ok(Math.abs(points[1]![axis] - points[0]![axis]) > 100000, "一直線から外へ引き出せる");
    const canvas = (await page.locator(".pg-canvas").boundingBox())!;
    for (const end of ["start", "end"] as const) {
      const h = (await page.locator(`[data-handle="line:${end}"]`).boundingBox())!,
        p = lineEndpoints(shape)[end];
      assert.ok(Math.abs(h.x + h.width / 2 - (canvas.x + (p.x * canvas.width) / deck.slideSize.cx)) < 1, "端点ハンドルが実際の端点にある");
      assert.ok(Math.abs(h.y + h.height / 2 - (canvas.y + (p.y * canvas.width) / deck.slideSize.cx)) < 1);
    }
    await begin(true);
    const detourPreview = await path.getAttribute("d");
    assert.equal(await page.locator('[data-handle^="adjust:"]').count(), 5, "Shiftのプレビューに新しい辺のハンドルが現れる");
    assert.deepEqual(await read(), opened);
    await page.mouse.up();
    await page.keyboard.up("Alt");
    await page.keyboard.up("Shift");
    assert.equal(await path.getAttribute("d"), detourPreview);
    const added = await read();
    assert.equal(connectorPathPoints(added.slides[0]!.elements[0] as ShapeElement).length, 8);
    assert.deepEqual(lineEndpoints(added.slides[0]!.elements[0] as ShapeElement), lineEndpoints(original));
    await history("undo");
    assert.deepEqual(await read(), opened);
    await history("redo");
    assert.deepEqual(await read(), added);
    await page.evaluate(async () => {
      const pg = window.playground;
      await pg.open(pg.save());
    });
    assert.deepEqual(await read(), added);
    await page.evaluate(() => window.playground.canvas.select(["c"]));
    await begin(true);
    await page.keyboard.press("Escape");
    await page.mouse.up();
    await page.keyboard.up("Alt");
    await page.keyboard.up("Shift");
    assert.deepEqual(await read(), added, "迂回の追加をEscapeで取り消せる");
  }
});

test("調整済みの自動経路をダブルクリックで初期化し、Undoで折れ位置を戻せる", async ({ page }) => {
  const f = createFrame(points(200), points(120), points(400), points(180));
  const bend = (f.cx * 3) / 4;
  const c = createShape("c", "line", f, {
    routing: "auto",
    connections: { start: { elementId: "a", side: "right" }, end: { elementId: "b", side: "left" } },
    connectorPath: {
      width: f.cx,
      height: f.cy,
      axis: "x",
      points: [
        { x: 0, y: 0 },
        { x: bend, y: 0 },
        { x: bend, y: f.cy },
        { x: f.cx, y: f.cy },
      ],
    },
  });
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createShape("a", "rect", createFrame(points(80), points(80), points(120), points(80))),
      createShape("b", "rect", createFrame(points(600), points(260), points(120), points(80))),
      c,
    ]),
  );
  await page.goto(serverURL("playground"));
  await page.evaluate((deck) => {
    const pg = window.playground;
    pg.replaceDocument(deck, {});
    pg.canvas.select(["c"]);
  }, deck);
  const read = () => page.evaluate(() => window.playground.canvas.editor.deck.slides[0]!.elements[2] as ShapeElement);
  assert.equal((await read()).connectorPath?.points[1]?.x, bend);
  await page.locator('[data-handle="adjust:0"]').dblclick();
  assert.equal((await read()).connectorPath?.points[1]?.x, f.cx / 2);
  await page.evaluate(() => window.playground.canvas.undo());
  assert.deepEqual((await read()).connectorPath, c.connectorPath);
});
