import assert from "node:assert/strict";
import {
  createDeck,
  createFrame,
  createGroup,
  createLine,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  points,
} from "@ptica/extension-office/model";
import type { Page } from "playwright";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1600, height: 1000 } });

const at = (x: number, y: number, w: number, h: number) => createFrame(points(x), points(y), points(w), points(h));

/** The mark, the area to press and the edges of the frame of the selection, on the screen. */
const measure = (page: Page) =>
  page.evaluate(() => {
    const overlay = document.querySelector(".pg-overlay")!;
    const rect = (node: Element) => {
      const { left, top, width, height } = node.getBoundingClientRect();
      return { left, top, width, height, x: left + width / 2, y: top + height / 2 };
    };
    const frame = overlay.querySelector(".pg-selection");
    return {
      frame: frame && rect(frame),
      line: frame && Number.parseFloat(getComputedStyle(frame).outlineWidth) * window.playground.canvas.state.view.zoom,
      handles: [...overlay.querySelectorAll<HTMLElement>("[data-handle]:not([data-table-border])")]
        .filter((node) => node.offsetWidth > 0)
        .map((node) => ({ id: node.dataset.handle!, mark: rect(node.querySelector(".cx-mark")!), area: rect(node) })),
    };
  });
const near = (actual: number, expected: number, message: string, tolerance = 0.6) =>
  assert.ok(Math.abs(actual - expected) <= tolerance, `${message}: ${actual}, expected ${expected}`);

test("handles-check", async ({ context }) => {
  const page = await context.newPage();
  const problems: string[] = [];
  page.on("pageerror", (error) => problems.push(error.message));
  await page.goto(serverURL("playground"));
  const deck = createDeck();
  deck.slides.push(
    createSlide("s", [
      createShape("box", "roundRect", at(300, 200, 200, 120)),
      createShape("small", "rect", at(100, 100, 20, 20)),
      createShape("turned", "rect", { ...at(600, 300, 120, 80), rot: 1800000 }),
      createTable("table", at(80, 380, 160, 80), 2, 2),
      createLine("line", { x: points(300), y: points(420) }, { x: points(500), y: points(460) }),
      createGroup("group", [createShape("in1", "rect", at(560, 60, 60, 40)), createShape("in2", "ellipse", at(660, 120, 60, 40))]),
      createTextBox("text", at(300, 40, 160, 40), createTextBody([createParagraph([])])),
    ]),
  );
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  const select = (...ids: string[]) => page.evaluate((ids) => window.playground.canvas.select(ids), ids);
  const zoomTo = (zoom: number) => page.evaluate((zoom) => window.playground.canvas.view.setZoom(zoom), zoom);

  // A change of the zoom keeps the size of everything, on the same nodes.
  await select("box");
  await page.evaluate(() => {
    for (const node of document.querySelectorAll(".pg-overlay [data-handle]")) node.setAttribute("data-kept", "");
  });
  for (const zoom of [0.4, 1, 2.5]) {
    await zoomTo(zoom);
    const { frame, handles, line } = await measure(page);
    near(line!, 2, `The line of the frame at ${zoom}`);
    for (const { id, mark } of handles) near(mark.width, id === "rotate" ? 16 : 10, `${id} at ${zoom}`);
    const area = (name: string) => handles.find(({ id }) => id === name)!;
    for (const id of ["shape:nw", "shape:e", "rotate"]) near(area(id).area.width, 24, `The area of ${id} at ${zoom}`);
    near(area("shape:se").mark.x, frame!.left + frame!.width, `The corner at ${zoom}`);
    near(frame!.top - area("rotate").mark.y, 20, `The distance of the rotate handle at ${zoom}`);
  }
  assert.equal(await page.locator(".pg-overlay [data-handle]:not([data-kept])").count(), 0, "The handles were not drawn again");

  // A turned element has a turned frame, and the corner handles are on it.
  await zoomTo(1);
  await select("turned");
  {
    const { handles } = await measure(page);
    const center = await page.evaluate(() => {
      const box = document.querySelector('.pg-canvas .cx-element[data-element-id="turned"]')!.getBoundingClientRect();
      return { x: box.left + box.width / 2, y: box.top + box.height / 2 };
    });
    const corner = handles.find(({ id }) => id === "shape:nw")!.mark;
    const [w, h] = [points(120), points(80)].map((n) => (n / deck.slideSize.cx) * 960);
    near(corner.x, center.x + (-w! / 2) * Math.cos(Math.PI / 6) + (h! / 2) * Math.sin(Math.PI / 6), "The turned corner");
    const frame = await page.locator('.pg-selection[data-element-id="turned"]').evaluate((node) => getComputedStyle(node).transform);
    assert.match(frame, /matrix\(0\.866/, "The frame is turned");
  }

  // On a small element only the corners stay, and a press in the middle takes hold of the element.
  await zoomTo(0.4);
  for (const id of ["small", "box"]) {
    await select(id);
    const { frame, handles } = await measure(page);
    if (id === "small")
      assert.deepEqual(
        handles.map(({ id }) => id).filter((id) => /:(n|e|s|w)$/.test(id)),
        [],
      );
    const hit = await page.evaluate(
      ({ x, y }) => (document.elementFromPoint(x, y) as HTMLElement | null)?.closest("[data-element-id]")?.className,
      { x: frame!.x, y: frame!.y },
    );
    assert.match(hit ?? "", /cx-element/, `The middle of ${id} is free`);
  }

  // No area covers the mark of another handle.
  for (const zoom of [0.4, 1, 2.5]) {
    await zoomTo(zoom);
    for (const id of ["box", "turned", "table", "line", "group", "text"]) {
      await select(id);
      const { handles } = await measure(page);
      for (const { id: name, mark } of handles) {
        const hit = await page.evaluate(({ x, y }) => {
          const node = document.elementFromPoint(x, y)?.closest<HTMLElement>("[data-handle]");
          return node?.dataset.handle ?? null;
        }, mark);
        const inside = await page.evaluate(({ x, y }) => {
          const { left, top, right, bottom } = document.querySelector(".pg-stage")!.getBoundingClientRect();
          return x > left && x < right && y > top && y < bottom;
        }, mark);
        if (inside) assert.equal(hit, name, `${name} of ${id} at ${zoom}`);
      }
    }
  }

  // The canvas tells the UI around it where the frame and the rotate handle are.
  await zoomTo(1);
  await select("box");
  const told = await page.evaluate(() => {
    const rects = window.playground.canvas.view.selectionRects()!;
    return { frame: rects.frame.toJSON(), rotate: rects.rotateHandle!.toJSON() };
  });
  const seen = await measure(page);
  near(told.frame.top, seen.frame!.top, "The told frame");
  near(told.rotate.bottom, seen.handles.find(({ id }) => id === "rotate")!.mark.top + 16, "The told rotate handle");
  await select();
  assert.equal(await page.evaluate(() => window.playground.canvas.view.selectionRects()), undefined);
  assert.deepEqual(problems, []);
});
