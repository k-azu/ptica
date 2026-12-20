import assert from "node:assert/strict";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
} from "@ptica/extension-office/model";
import { expect } from "playwright/test";
import { closeSlideSidebar, hoverSlideSidebar, pinSlideSidebar } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1400, height: 900 } });

const fixture = () => ({
  ...createEmptyDeck(),
  slides: [
    createSlide("first", [createShape("shape", "rect", createFrame(1700000, 2100000, 1600000, 900000))]),
    createSlide("second"),
    createSlide("third"),
  ],
});

test("scroll-check", async ({ page }) => {
  await page.goto(serverURL("playground"));
  const deck = fixture();
  await page.evaluate((deck) => {
    const pg = window.playground;
    pg.replaceDocument(deck, {});
    pg.canvas.view.setZoom(2);
  }, deck);
  const stage = page.locator(".pg-stage");
  await stage.evaluate((node) => {
    node.addEventListener("wheel", (event) => {
      (node as HTMLElement).dataset.wheelTime = String((event as WheelEvent).timeStamp);
    });
  });
  const index = () => page.evaluate(() => window.playground.canvas.state.slideIndex);
  const scroll = () =>
    stage.evaluate((node) => ({ top: node.scrollTop, max: node.scrollHeight - node.clientHeight, left: node.scrollLeft }));
  const wheel = async (deltaY: number, deltaX = 0) => {
    await stage.hover({ position: { x: 500, y: 300 } });
    await page.mouse.wheel(deltaX, deltaY);
  };
  assert.ok((await scroll()).max > 100);
  await wheel(120);
  await expect.poll(async () => (await scroll()).top).toBeGreaterThan(0);
  assert.equal(await index(), 0, "スライド内をスクロールできる間は切り替えない");
  await stage.evaluate((node) => {
    node.scrollTop = node.scrollHeight - node.clientHeight - 10;
    node.scrollLeft = 60;
  });
  await wheel(120);
  await expect.poll(async () => (await scroll()).top).toBe((await scroll()).max);
  assert.equal(await index(), 0, "端へ到達するホイールだけではスライドを切り替えない");
  await wheel(120);
  await expect.poll(index).toBe(1);
  assert.equal((await scroll()).top, 0, "次のスライドは上端から表示する");
  assert.equal((await scroll()).left, 60, "横の表示位置は保つ");
  await stage.evaluate((node) => {
    // 検証用通信にかかる時間に依存せず、直前のホイールに続く慣性を再現する。
    const timeStamp = Number((node as HTMLElement).dataset.wheelTime) + 1;
    for (let i = 0; i < 10; i++) {
      const event = new WheelEvent("wheel", { deltaY: 120, bubbles: true, cancelable: true });
      Object.defineProperty(event, "timeStamp", { value: timeStamp });
      node.dispatchEvent(event);
    }
  });
  assert.equal(await index(), 1, "同じ操作の慣性で何枚も飛ばない");
  assert.equal((await scroll()).top, 0, "慣性で次のスライド内も勝手に進めない");
  // Pause the wheel longer than the 220 ms that ends a gesture, then turn it the other way.
  await page.waitForTimeout(300);
  await wheel(-120);
  await expect.poll(index).toBe(0);
  assert.equal((await scroll()).top, (await scroll()).max, "前のスライドは下端から表示する");

  await page.evaluate(() => window.playground.canvas.view.setZoom("fit"));
  // Longer than the 220 ms pause after which the canvas takes a wheel as a new gesture.
  await page.waitForTimeout(300);
  assert.ok((await scroll()).max <= 1);
  await wheel(-120);
  assert.equal(await index(), 0, "先頭から前へは移動しない");
  await wheel(120, 200);
  assert.equal(await index(), 0, "横方向のスクロールでは切り替えない");
  await wheel(120);
  await expect.poll(index).toBe(1);
  // Longer than the 220 ms pause after which the canvas takes a wheel as a new gesture.
  await page.waitForTimeout(300);
  await wheel(120);
  await expect.poll(index).toBe(2);
  // Longer than the 220 ms pause after which the canvas takes a wheel as a new gesture.
  await page.waitForTimeout(300);
  await wheel(120);
  assert.equal(await index(), 2, "末尾から次へは移動しない");
  await page.keyboard.down("Control");
  await wheel(-120);
  await page.keyboard.up("Control");
  await expect.poll(() => page.evaluate(() => window.playground.canvas.state.view.fit)).toBe(false);
  assert.equal(await index(), 2, "Ctrl+ホイールは拡大だけを行う");
  await page.locator(".pg-inspector").hover();
  await page.mouse.wheel(0, -300);
  assert.equal(await index(), 2, "サイドパネル上のスクロールでは切り替えない");
  assert.deepEqual(await page.evaluate(() => window.playground.canvas.editor.deck), deck, "閲覧操作で文書を変更しない");
});

test("キーボードで別スライドに貼り付けても元の位置を保つ", async ({ page, context }) => {
  await context.grantPermissions(["clipboard-read", "clipboard-write"]);
  await page.goto(serverURL("playground"));
  const deck = fixture();
  await page.evaluate((deck) => {
    const pg = window.playground;
    pg.replaceDocument(deck, {});
    pg.canvas.select(["shape"]);
  }, deck);
  await page.locator(".pg-canvas").focus();
  await page.keyboard.press("Control+c");
  await page.evaluate(() => window.playground.canvas.selectSlide(1));
  await page.locator(".pg-canvas").focus();
  await page.keyboard.press("Control+v");
  const elements = () => page.evaluate(() => window.playground.canvas.editor.deck.slides[1]!.elements);
  await expect.poll(async () => (await elements()).length).toBe(1);
  assert.deepEqual((await elements())[0]!.frame, deck.slides[0]!.elements[0]!.frame);
  assert.notEqual((await elements())[0]!.id, "shape");
  await page.keyboard.press("Control+z");
  await expect.poll(async () => (await elements()).length).toBe(0);
  await page.keyboard.press("Control+Shift+z");
  await expect.poll(async () => (await elements()).length).toBe(1);
  assert.deepEqual((await elements())[0]!.frame, deck.slides[0]!.elements[0]!.frame);
});

test("閉じた一覧でも全件を生成・更新し、展開とスクロールでDOMを再利用する", async ({ page }) => {
  await page.goto(serverURL("playground"));
  const deck = createEmptyDeck();
  deck.slides = Array.from({ length: 20 }, (_, i) =>
    createSlide(`slide-${i}`, [
      createTextBox(
        `text-${i}`,
        createFrame(100000, 100000, 4000000, 2000000),
        createTextBody([createParagraph([createTextRun(`本文${i}。折り返しと、句読点の確認。`)], { align: "center" })]),
      ),
    ]),
  );
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  await closeSlideSidebar(page);
  // Thumbnails are drawn in idle time after opening, even with the list closed, and kept from then on.
  await expect(page.locator(".pg-slide-panel")).toBeHidden();
  await expect(page.locator(".pg-thumb .cx-text")).toHaveCount(20);
  const last = page.locator('.pg-thumb[data-slide-id="slide-19"] .cx-text');
  await expect(last).toContainText("本文19");
  const first = await page.locator('.pg-thumb[data-slide-id="slide-0"] .cx-text').elementHandle();
  const next = structuredClone(deck);
  const shape = next.slides[19]!.elements[0]!;
  if (shape.type !== "shape") throw new Error("テキスト図形が必要です");
  shape.text = createTextBody([createParagraph([createTextRun("非表示中に更新。")], { align: "center" })]);
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}, { preserveView: true }), next);
  await expect(last).toContainText("非表示中に更新。");
  await expect(page.locator(".pg-slide-panel")).toBeHidden();
  const retained = await last.elementHandle();
  await pinSlideSidebar(page);
  await last.scrollIntoViewIfNeeded();
  expect(await last.evaluate((node, retained) => node === retained, retained)).toBe(true);
  expect(await page.locator('.pg-thumb[data-slide-id="slide-0"] .cx-text').evaluate((node, first) => node === first, first)).toBe(true);
  await page.evaluate(() => window.playground.canvas.selectSlide(19));
  expect(await last.innerHTML()).toBe(await page.locator(".pg-canvas .cx-text").innerHTML());
});

test("scroll-check: the slide list scrolls the current slide in at the edge it scrolls toward, and opens where it was left", async ({
  page,
}) => {
  await page.goto(serverURL("playground"));
  const deck = createEmptyDeck();
  deck.slides = Array.from({ length: 40 }, (_, i) => createSlide(`follow-${i}`));
  await page.evaluate((deck) => {
    window.playground.replaceDocument(deck, {});
    window.playground.canvas.selectSlide(30);
  }, deck);
  const list = page.locator(".pg-slides");
  // Where a thumbnail lies in the visible height of the list: 0 is its top edge and 1 its bottom edge.
  const place = (id: string) =>
    list.evaluate((node, id) => {
      const bounds = node.getBoundingClientRect();
      const thumb = node.querySelector(`.pg-thumb[data-slide-id="${id}"]`)!.getBoundingClientRect();
      return { top: (thumb.top - bounds.top) / node.clientHeight, bottom: (thumb.bottom - bounds.top) / node.clientHeight };
    }, id);
  const atBottom = async (id: string) => {
    const { top, bottom } = await place(id);
    return top >= 0 && bottom <= 1 && bottom > 0.95;
  };
  const atTop = async (id: string) => {
    const { top, bottom } = await place(id);
    return top >= 0 && bottom <= 1 && top < 0.05;
  };
  const scrollTop = () => list.evaluate((node) => node.scrollTop);
  const toTop = () => list.evaluate((node) => (node.scrollTop = 0));
  const select = (index: number) => page.evaluate((index) => window.playground.canvas.selectSlide(index), index);
  const frames = () => page.evaluate(() => new Promise((resolve) => requestAnimationFrame(() => requestAnimationFrame(resolve))));

  await expect.poll(() => atBottom("follow-30"), { message: "a slide below the shown part comes in at the bottom edge" }).toBe(true);
  await toTop();
  await page.locator(".pg-canvas").click({ position: { x: 5, y: 5 } });
  await page.keyboard.press("PageDown");
  await expect
    .poll(() => atBottom("follow-31"), { message: "a slide far below the shown part also comes in at the bottom edge" })
    .toBe(true);
  for (const id of ["follow-32", "follow-33", "follow-34", "follow-35"]) {
    const before = await scrollTop();
    await page.keyboard.press("PageDown");
    await expect.poll(async () => (await place(id)).bottom <= 1, { message: `${id} comes into view` }).toBe(true);
    assert.ok((await scrollTop()) - before < 140, "moving to the next slide scrolls the list by at most one thumbnail");
  }
  assert.ok(await atBottom("follow-35"), "the next slide stays at the edge the list scrolls toward");
  await list.evaluate((node) => (node.scrollTop = node.scrollHeight));
  await select(10);
  await expect.poll(() => atTop("follow-10"), { message: "a slide above the shown part comes in at the top edge" }).toBe(true);
  await select(35);
  await expect.poll(() => atBottom("follow-35")).toBe(true);

  await page.evaluate(() => window.playground.canvas.view.setZoom("fit"));
  await toTop();
  const stage = (await page.locator(".pg-stage").boundingBox())!;
  await page.mouse.move(stage.x + stage.width / 2, stage.y + stage.height / 2);
  await page.mouse.wheel(0, 120);
  await expect.poll(() => page.evaluate(() => window.playground.canvas.state.slideIndex)).toBe(36);
  await expect.poll(() => atBottom("follow-36"), { message: "moving by the wheel also scrolls the slide in at the edge" }).toBe(true);

  // Opening at the place the list was left differs from scrolling in from the top, which would put follow-20 at the bottom.
  await select(20);
  await expect.poll(() => atTop("follow-20"), { message: "a slide above the shown part comes in at the top edge" }).toBe(true);
  await frames();
  const left = await scrollTop();
  const markers = page.locator(".pg-slide-markers");
  await closeSlideSidebar(page);
  await hoverSlideSidebar(page, markers);
  await expect.poll(scrollTop, { message: "the list opens where it was left" }).toBeCloseTo(left, 0);
  await closeSlideSidebar(page);
  await select(21);
  await hoverSlideSidebar(page, markers);
  await expect
    .poll(scrollTop, { message: "a slide moved to while the list was closed and still in view keeps the place" })
    .toBeCloseTo(left, 0);
  await closeSlideSidebar(page);
  await select(5);
  await hoverSlideSidebar(page, markers);
  await expect.poll(() => atTop("follow-5"), { message: "a slide above the place the list was left comes in at the top edge" }).toBe(true);

  await toTop();
  const version = await page.evaluate(() => {
    const canvas = window.playground.canvas;
    canvas.execute([{ type: "setSlideProps", slideId: "follow-5", props: { notes: "edited" } }], "notes");
    return canvas.editor.version;
  });
  assert.ok(version > 0);
  await frames();
  assert.equal(await scrollTop(), 0, "editing the current slide keeps the position the user scrolled to");
});

test("ドックの高さ変更をスクロール余白に反映し、文書の再描画では高さを読み直さない", async ({ page }) => {
  await page.goto(serverURL("playground"));
  const dock = page.locator(".pg-dock");
  const space = page.locator(".pg-canvas-space");
  await dock.evaluate((el) => {
    el.style.height = "96px";
    el.style.boxSizing = "border-box";
  });
  await expect(space).toHaveCSS("margin-bottom", "96px");
  const reads = await dock.evaluate((el) => {
    let reads = 0;
    const height = Object.getOwnPropertyDescriptor(HTMLElement.prototype, "offsetHeight")!.get!;
    Object.defineProperty(el, "offsetHeight", {
      configurable: true,
      get() {
        reads++;
        return height.call(this);
      },
    });
    try {
      const pg = window.playground;
      pg.canvas.view.refresh();
      pg.canvas.view.refresh();
      return reads;
    } finally {
      Reflect.deleteProperty(el, "offsetHeight");
    }
  });
  assert.equal(reads, 0);
});

test("scroll-check: text overflowing the edited box can still be scrolled into view", async ({ page }) => {
  await page.goto(serverURL("playground"));
  const deck = createEmptyDeck();
  // A box near the bottom edge whose 30 lines overflow far below the slide.
  const box = createShape("long", "rect", createFrame(1270000, 6096000, 2540000, 508000));
  box.text = createTextBody(Array.from({ length: 30 }, (_, i) => createParagraph([createTextRun(`Line ${i + 1}`)])));
  box.text.autofit = { kind: "none" };
  deck.slides.push(createSlide("s", [box]));
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  const stage = page.locator(".pg-stage");
  await page.locator('.pg-canvas [data-element-id="long"]').waitFor();
  const before = await stage.evaluate((node) => node.scrollHeight);
  await page.evaluate(() => window.playground.canvas.startEditing("long"));
  await page.locator('.pg-canvas [contenteditable="true"]').waitFor();
  const editing = await stage.evaluate((node) => {
    node.scrollTop = node.scrollHeight;
    const last = [...node.querySelectorAll('[contenteditable="true"] .cx-p')].at(-1)!.getBoundingClientRect();
    return { scrollHeight: node.scrollHeight, lastBottom: last.bottom, stageBottom: node.getBoundingClientRect().bottom };
  });
  assert.ok(editing.scrollHeight >= before - 1, `editing shrank the scrollable area: ${JSON.stringify({ before, editing })}`);
  assert.ok(editing.lastBottom <= editing.stageBottom + 1, `the last line cannot be scrolled into view: ${JSON.stringify(editing)}`);
});
