// What a test with a touch screen uses. The page needs hasTouch.
import type { Page } from "playwright";
import { settled } from "./editor-controls.ts";

export interface Point {
  readonly x: number;
  readonly y: number;
}
export const add = ({ x, y }: Point, dx: number, dy: number): Point => ({ x: x + dx, y: y + dy });

/** The fingers on the screen, as the browser gets them from a touch screen. */
export async function fingers(page: Page) {
  const cdp = await page.context().newCDPSession(page);
  const send = (type: "touchStart" | "touchMove" | "touchEnd", ...points: Point[]) =>
    cdp.send("Input.dispatchTouchEvent", { type, touchPoints: points.map((point, id) => ({ ...point, id })) });
  /** The fingers stop before they lift: from moving ones Chromium starts a fling, which takes the next press for itself. */
  const up = async () => {
    await page.waitForTimeout(100);
    await send("touchEnd");
    await settled(page);
  };
  return {
    up,
    down: (...points: Point[]) => send("touchStart", ...points),
    move: (...points: Point[]) => send("touchMove", ...points),
    /** Drags with small steps, as a finger does. */
    async drag(from: Point, dx: number, dy: number): Promise<void> {
      await send("touchStart", from);
      for (let i = 1; i <= 10; i++) await send("touchMove", add(from, (dx * i) / 10, (dy * i) / 10));
      await up();
    },
    async tap(point: Point): Promise<void> {
      await send("touchStart", point);
      await send("touchEnd");
      await settled(page);
    },
  };
}

/** The middle of the first element that a selector names. */
export const middle = async (page: Page, selector: string): Promise<Point> => {
  const box = (await page.locator(selector).first().boundingBox())!;
  return { x: box.x + box.width / 2, y: box.y + box.height / 2 };
};

/** The controls on screen that a finger can miss, or that are outside the window. The handles on the canvas have their own test. */
export const missed = (page: Page) =>
  page.evaluate(() => {
    const controls = document.querySelectorAll<HTMLElement>("button, summary, select, input, [role=option], [role=tab], [role=menuitem]");
    return [...controls].flatMap((node) => {
      if (!node.checkVisibility() || node.closest(".cx-slide, .cx-handles, .pg-table-bands, .pg-slide-markers")) return [];
      const { x, right, width, height } = (node.closest("label, .pg-control, .pg-zoom-choice") ?? node).getBoundingClientRect();
      if (width >= 43.9 && height >= 43.9 && x >= 0 && right <= innerWidth) return [];
      return [`${node.ariaLabel ?? node.textContent} ${width}x${height} at ${x}`];
    });
  });
