import assert from "node:assert/strict";
import {
  createDeck,
  createFrame,
  createGroup,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  points,
} from "@ptica/extension-office/model";
import type { Page } from "playwright";
import { expect } from "playwright/test";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1600, height: 1000 } });

const at = (x: number, y: number, w: number, h: number) => createFrame(points(x), points(y), points(w), points(h));
const text = (value: string) => createTextBody([createParagraph([createTextRun(value)])]);

async function open(page: Page, elements: ReturnType<typeof createSlide>["elements"]): Promise<void> {
  await page.goto(serverURL("playground"));
  const deck = createDeck();
  deck.slides.push(createSlide("s", elements));
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
}
const state = (page: Page) =>
  page.evaluate(() => {
    const { selection, cells, mode } = window.playground.canvas.state;
    return { selection, cells, mode: mode.kind, onSlide: document.activeElement?.classList.contains("pg-canvas") };
  });

test("selecting-check", async ({ page }) => {
  await test.step("walks over the slide with Tab and out of it", async () => {
    await open(page, [createShape("a", "rect", at(100, 100, 100, 60)), createTextBox("b", at(300, 100, 100, 60), text("本文"))]);
    await page.locator(".pg-canvas").focus();
    for (const id of ["a", "b"]) {
      await page.keyboard.press("Tab");
      assert.deepEqual(await state(page), { selection: [id], cells: null, mode: "select", onSlide: true });
    }
    await page.keyboard.press("Tab");
    assert.equal((await state(page)).onSlide, false, "The focus leaves the slide past the last element");
    await page.keyboard.press("Shift+Tab");
    assert.equal((await state(page)).onSlide, true, "and comes back");
    await page.keyboard.press("Shift+Tab");
    assert.deepEqual((await state(page)).selection, ["a"]);
    await page.keyboard.press("Shift+Tab");
    assert.equal((await state(page)).onSlide, false, "It leaves before the first element too");
  });

  await test.step("types into a cell that is selected, and goes back one step at a time", async () => {
    await open(page, [createTable("t", at(100, 100, 300, 120), 2, 2)]);
    const cells = await page.evaluate(() => {
      const table = window.playground.canvas.editor.deck.slides[0]!.elements[0]!;
      return table.type === "table" ? table.cells.map((cell) => cell.id) : [];
    });
    const box = (await page.locator(`.pg-canvas [data-cell-id="${cells[0]}"]`).boundingBox())!;
    await page.mouse.click(box.x + box.width / 2, box.y + box.height / 2);
    assert.equal((await state(page)).cells?.focus, cells[0]);
    await page.keyboard.press("ArrowRight");
    await page.keyboard.press("ArrowDown");
    assert.equal((await state(page)).cells?.focus, cells[3]);
    await page.keyboard.type("120");
    assert.equal((await state(page)).mode, "text");
    const written = await page.evaluate((id) => {
      const table = window.playground.canvas.editor.deck.slides[0]!.elements[0]!;
      const cell = table.type === "table" ? table.cells.find((c) => c.id === id) : undefined;
      return cell?.text.paragraphs.flatMap(({ inlines }) => inlines.map((inline) => (inline.type === "text" ? inline.text : ""))).join("");
    }, cells[3]!);
    assert.equal(written, "120");
    const steps = [];
    for (let i = 0; i < 3; i++) {
      await page.keyboard.press("Escape");
      const { mode, cells, selection } = await state(page);
      steps.push([mode, cells?.focus ?? null, selection.length]);
    }
    assert.deepEqual(steps, [
      ["select", cells[3], 1],
      ["select", null, 1],
      ["select", null, 0],
    ]);
  });

  /** The box of an element or a handle on the screen. */
  const boxOf = async (selector: string) => (await page.locator(selector).first().boundingBox())!;
  const middle = async (selector: string) => {
    const box = await boxOf(selector);
    return [box.x + box.width / 2, box.y + box.height / 2] as const;
  };
  const element = (id: string) => `.pg-canvas .cx-element[data-element-id="${id}"]`;
  const round = ({ x, y, width, height }: { x: number; y: number; width: number; height: number }) => [x, y, width, height].map(Math.round);
  const children = () => [
    createShape("a", "rect", at(100, 100, 100, 60), { text: text("A") }),
    createShape("b", "rect", at(260, 140, 100, 60), { text: text("B") }),
  ];

  await test.step("goes into a turned group with a double click, moves a child with the pointer and types into it", async () => {
    await open(page, [createGroup("g", children(), { rot: 5400000 }), createShape("c", "rect", at(600, 100, 100, 60))]);
    await page.mouse.click(...(await middle(element("a"))));
    assert.deepEqual((await state(page)).selection, ["g"]);
    await page.waitForTimeout(600);
    await page.mouse.dblclick(...(await middle(element("a"))));
    assert.deepEqual((await state(page)).selection, ["a"]);
    // The frames lie on what is drawn: the child, and the group as far as its children reach.
    const frame = async (selector: string) => round(await boxOf(`.pg-overlay ${selector}`));
    assert.deepEqual(await frame('.pg-selection[data-element-id="a"]'), round(await boxOf(element("a"))));
    const [ax, ay, , ah] = round(await boxOf(element("a")));
    const [bx, by, , bh] = round(await boxOf(element("b")));
    const [gx, gy, , gh] = await frame('[data-open-group="g"]');
    assert.deepEqual([gx, gy, gy! + gh!], [Math.min(ax!, bx!), Math.min(ay!, by!), Math.max(ay! + ah!, by! + bh!)]);
    const from = await middle(element("a"));
    await page.mouse.move(...from);
    await page.mouse.down();
    await page.keyboard.down("Alt");
    await page.mouse.move(from[0] + 90, from[1] + 40, { steps: 5 });
    const moving = await middle(element("a"));
    assert.deepEqual([Math.round(moving[0] - from[0]), Math.round(moving[1] - from[1])], [90, 40]);
    await page.mouse.up();
    await page.keyboard.up("Alt");
    const to = await middle(element("a"));
    assert.deepEqual([Math.round(to[0] - from[0]), Math.round(to[1] - from[1])], [90, 40]);
    assert.deepEqual(await frame('.pg-selection[data-element-id="a"]'), round(await boxOf(element("a"))));
    await page.waitForTimeout(600);
    await page.mouse.dblclick(...to);
    assert.equal((await state(page)).mode, "text");
    await page.keyboard.press("End");
    await page.keyboard.type("1");
    await page.keyboard.press("Escape");
    assert.match((await page.locator(element("a")).textContent())!, /^A1/);
    await page.keyboard.press("Escape");
    assert.deepEqual((await state(page)).selection, ["g"]);
  });

  await test.step("scales and turns several elements as the frame around them shows", async () => {
    await open(page, [createGroup("g", children()), createShape("c", "rect", at(420, 100, 100, 60))]);
    await page.evaluate(() => window.playground.canvas.select(["g", "c"]));
    const boxes = async () => Promise.all(["a", "b", "c"].map(async (id) => boxOf(element(id))));
    const before = await boxes();
    const corner = await middle('.pg-overlay [data-handle="group:se"] > .cx-mark');
    const origin = before[0]!;
    await page.mouse.move(...corner);
    await page.mouse.down();
    await page.mouse.move(corner[0] + (corner[0] - origin.x) / 2, corner[1] + (corner[1] - origin.y) / 2, { steps: 5 });
    await page.mouse.up();
    const scaled = await boxes();
    for (const [i, { x, y, width, height }] of scaled.entries()) {
      const old = before[i]!;
      const expected = [origin.x + (old.x - origin.x) * 1.5, origin.y + (old.y - origin.y) * 1.5, old.width * 1.5, old.height * 1.5];
      for (const [j, value] of [x, y, width, height].entries())
        assert.ok(Math.abs(value - expected[j]!) < 1.5, `Box ${i} is ${value} at ${j}, expected ${expected[j]}`);
    }
    await page.keyboard.press("Control+z");
    assert.deepEqual((await boxes()).map(round), before.map(round));
    // A quarter turn takes the handle from above the middle to the right of it.
    const frame = await boxOf(".pg-overlay .pg-selection:not([data-part])");
    const center = [frame.x + frame.width / 2, frame.y + frame.height / 2] as const;
    await page.mouse.move(...(await middle('.pg-overlay [data-handle="rotate"] > .cx-mark')));
    await page.mouse.down();
    await page.keyboard.down("Shift");
    await page.mouse.move(center[0] + 200, center[1] + 4, { steps: 5 });
    await page.mouse.up();
    await page.keyboard.up("Shift");
    const [a, , c] = await boxes();
    // What was at the left is now above, with the width and the height changed over.
    assert.ok(a!.y < c!.y && Math.abs(a!.width - before[0]!.height) < 1.5 && Math.abs(c!.height - before[2]!.width) < 1.5);
    await page.keyboard.press("Control+z");
    assert.deepEqual((await boxes()).map(round), before.map(round));
    assert.deepEqual((await state(page)).selection, ["g", "c"]);
  });

  await test.step("outlines what a press would select, without laying out the slide", async () => {
    const row = Array.from({ length: 60 }, (_, i) => createShape(`r${i}`, "rect", at(20 + i * 15, 300, 12, 60), { text: text(`${i}`) }));
    await open(page, [createGroup("g", children(), { rot: 5400000 }), ...row]);
    const outline = page.locator(".pg-pointed > [data-pointed]");
    await page.mouse.move(...(await middle(element("b"))));
    assert.equal(await outline.getAttribute("data-pointed"), "g");
    await page.mouse.dblclick(...(await middle(element("a"))));
    assert.equal(await outline.count(), 0, "What is selected has its frame");
    await page.mouse.move(...(await middle(element("b"))));
    assert.deepEqual(round((await outline.boundingBox())!), round(await boxOf(element("b"))));
    await page.mouse.move(...(await middle(element("r0"))));
    const cdp = await page.context().newCDPSession(page);
    await cdp.send("Performance.enable");
    const layouts = async () => (await cdp.send("Performance.getMetrics")).metrics.find(({ name }) => name === "LayoutCount")!.value;
    const moveTo = async (x: number, y: number) => {
      await page.mouse.move(x, y);
      await page.evaluate(() => new Promise((done) => requestAnimationFrame(done)));
    };
    // The words for a screen reader come after the double click and lay out their own box.
    await expect(page.locator(".pg-spoken")).toContainText("グループの中");
    const first = await boxOf(element("r0"));
    const before = await layouts();
    for (let i = 0; i < 20; i++) await moveTo(first.x + 3 + (i % 5), first.y + 5 + i);
    assert.equal(await layouts(), before, "Moving over one element lays out nothing");
    const browser = page.context().browser()!;
    await browser.startTracing(page, { categories: ["devtools.timeline"] });
    for (let i = 1; i < 10; i++) await moveTo(...(await middle(element(`r${i}`))));
    assert.equal(await outline.getAttribute("data-pointed"), "r9");
    const events: { name: string; args?: { beginData?: { dirtyObjects: number } } }[] = JSON.parse(
      (await browser.stopTracing()).toString(),
    ).traceEvents;
    const dirty = events.flatMap(({ name, args }) => (name === "Layout" && args?.beginData ? [args.beginData.dirtyObjects] : []));
    assert.ok(dirty.length >= 9 && Math.max(...dirty) < 30, `Only the outline and what contains it: ${dirty}`);
  });
});
