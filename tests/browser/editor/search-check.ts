import { chartFromTsv } from "@ptica/drawingml/chart";
import { createChart } from "@ptica/extension-chart";
import {
  createDeck,
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
} from "@ptica/extension-office/model";
import type { Page } from "playwright";
import { expect } from "playwright/test";
import { serverURL, test } from "../../playwright/fixtures.ts";

const body = (text: string) => createTextBody([createParagraph([createTextRun(text)])]);
const query = (page: Page) => page.getByRole("textbox", { name: "検索する文字", exact: true });
const count = (page: Page) => page.locator(".pg-find-count");
const hits = (page: Page) => page.locator(".pg-find-hit");
/** The words that the mark lies on, and how far its edges are from theirs. */
const marked = (page: Page) =>
  page.evaluate(() => {
    const mark = document.querySelector(".pg-find-hit")!.getBoundingClientRect();
    const walker = document.createTreeWalker(document.querySelector(".pg-canvas")!, NodeFilter.SHOW_TEXT);
    const found: string[] = [];
    while (walker.nextNode()) {
      const node = walker.currentNode as Text;
      for (let from = 0; from < node.length; from++) {
        const range = document.createRange();
        range.setStart(node, from);
        range.setEnd(node, from + 1);
        const { left, right, top, bottom, width } = range.getBoundingClientRect();
        const middle = [(left + right) / 2, (top + bottom) / 2] as const;
        if (width && middle[0] > mark.left && middle[0] < mark.right && middle[1] > mark.top && middle[1] < mark.bottom)
          found.push(node.data[from]!);
      }
    }
    return found.join("");
  });

test.beforeEach(async ({ page }) => {
  await page.goto(serverURL("playground"));
  const deck = createEmptyDeck();
  const table = createTable("table", createFrame(500000, 3000000, 6000000, 1000000), 1, 2);
  table.cells[1]!.text = body("Our sales here");
  deck.slides = [
    createSlide("slide-1", [createTextBox("title", createFrame(500000, 700000, 4000000, 600000), body("Report"))]),
    {
      ...createSlide("slide-2", [createTextBox("box", createFrame(500000, 700000, 6000000, 600000), body("The sales of June")), table]),
      notes: "Talk about sales",
    },
    createSlide("slide-3", [
      createChart("chart", createFrame(1500000, 700000, 8000000, 5000000), {
        ...chartFromTsv("Month\tsales\nMay\t10\nJune\t20", "bar", "sales"),
        valueAxis: { title: "Value of sales" },
      }),
    ]),
  ];
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  await page.locator(".pg-canvas").focus();
});

// Each match is marked where it is drawn: in a text box, a cell, the notes, and each of the equal texts of a chart.
test("search-check", async ({ page }) => {
  await page.keyboard.press("Control+f");
  await page.keyboard.type("sales");
  await expect(count(page)).toHaveText("1 / 6");
  for (const at of ["1 / 6", "2 / 6"]) {
    await expect(count(page)).toHaveText(at);
    await expect(hits(page)).toHaveCount(1);
    expect(await marked(page)).toBe("sales");
    await expect(page.locator(".pg-bubble")).toBeHidden();
    await expect(page.locator(".pg-selection")).toHaveCount(0);
    await page.keyboard.press("Enter");
  }
  await expect(page.locator(".pg-notes-found mark")).toHaveText("sales");
  await expect(hits(page)).toHaveCount(0);
  const tops: number[] = [];
  for (const at of ["4 / 6", "5 / 6", "6 / 6"]) {
    await page.keyboard.press("Enter");
    await expect(count(page)).toHaveText(at);
    await expect(hits(page)).toHaveCount(1);
    if (at !== "6 / 6") expect(await marked(page)).toBe("sales");
    tops.push((await hits(page).boundingBox())!.y);
  }
  // The title, the legend under the chart, and the title of the axis, which stands upright.
  expect(tops[0]!).toBeLessThan(tops[2]!);
  expect(tops[2]!).toBeLessThan(tops[1]!);
  const upright = (await hits(page).boundingBox())!;
  expect(upright.height).toBeGreaterThan(upright.width);

  await page.keyboard.press("Control+h");
  await page.keyboard.type("costs");
  await page.getByRole("button", { name: "すべて置換", exact: true }).click();
  await expect(count(page)).toHaveText("見つかりません");
  await expect(page.locator('.pg-canvas .cx-element[data-element-id="chart"]')).toContainText("Value of costs");
  await expect(query(page)).toBeFocused();
  await page.keyboard.press("Escape");
  await page.keyboard.press("Control+z");
  await expect(page.locator('.pg-canvas .cx-element[data-element-id="chart"]')).toContainText("Value of sales");
});

test("search-check: closes from the canvas with one Escape, and leaves the found words selected when it closes from its field", async ({
  page,
}) => {
  await page.keyboard.press("Control+f");
  await page.keyboard.type("June");
  await expect(hits(page)).toHaveCount(1);
  await page.locator('.pg-canvas .cx-element[data-element-id="table"]').first().click();
  await expect(page.locator(".pg-find")).toBeVisible();
  await page.keyboard.press("Escape");
  await expect(page.locator(".pg-find")).toBeHidden();
  await expect(hits(page)).toHaveCount(0);
  expect(await page.evaluate(() => window.playground.canvas.state.selection)).toEqual(["table"]);

  await page.keyboard.press("Control+f");
  await page.keyboard.press("Escape");
  expect(await page.evaluate(() => getSelection()?.toString())).toBe("June");
  await page.keyboard.type("May");
  await expect(page.locator('.pg-canvas .cx-element[data-element-id="box"]')).toContainText("The sales of May");
});

test("search-check: a small window shows the notes for a match in them, and the slide again for the next one", async ({ page }) => {
  await page.setViewportSize({ width: 320, height: 640 });
  await page.locator(".pg-panel-toggle").click();
  await expect(page.locator(".pg-inspector")).toBeHidden();
  await page.locator(".pg-canvas").focus();
  await page.keyboard.press("Control+f");
  await page.keyboard.type("sales");
  await page.keyboard.press("Enter");
  await page.keyboard.press("Enter");
  await expect(page.locator(".pg-notes-found mark")).toBeVisible();
  const [window, notes] = [(await page.locator(".pg-find").boundingBox())!, (await page.locator(".pg-inspector").boundingBox())!];
  expect(window.y + window.height).toBeLessThan(notes.y);
  await page.keyboard.press("Enter");
  await expect(page.locator(".pg-inspector")).toBeHidden();
  await expect(hits(page)).toBeVisible();
  // The words and the count both fit in the field.
  await expect(count(page)).toHaveText("4 / 6");
  const free = await query(page).evaluate((node) => {
    const { paddingRight } = getComputedStyle(node);
    const count = node.nextElementSibling!.getBoundingClientRect();
    return [Number.parseFloat(paddingRight) - (node.getBoundingClientRect().right - count.left), node.clientWidth - node.scrollWidth];
  });
  expect(free[0]).toBeGreaterThanOrEqual(0);
  expect(free[1]).toBe(0);
});

test("search-check: leads from a layout back to the slide, where the typed words are searched for", async ({ page }) => {
  await page.evaluate(({ masters, masterLayouts }) => {
    const pg = window.playground;
    pg.replaceDocument({ ...pg.canvas.editor.deck, masters: masters!, masterLayouts: masterLayouts! }, {});
    pg.canvas.openDesign(masterLayouts![0]!.id);
  }, createDeck());
  await page.locator(".pg-canvas").focus();
  await page.keyboard.press("Control+f");
  await expect(page.locator(".pg-find")).toBeHidden();
  await page.getByRole("button", { name: "編集に戻って検索", exact: true }).click();
  await expect(query(page)).toBeFocused();
  await expect(page.locator(".pg-way-back")).toBeHidden();
  await page.keyboard.type("June");
  await expect(count(page)).toHaveText("1 / 2");
  expect(await page.evaluate(() => window.playground.canvas.state.slideId)).toBe("slide-2");
});
