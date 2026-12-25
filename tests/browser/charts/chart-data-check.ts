// The data of a chart in its table under the canvas, and one series of a chart, as a person uses them.
import { type ChartElement, chartFromTsv, createChart } from "@ptica/extension-chart";
import { createEmptyDeck, createFrame, createSlide, points } from "@ptica/extension-office/model";
import type { Page } from "playwright";
import { expect } from "playwright/test";
import { settled } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1280, height: 800 }, permissions: ["clipboard-read", "clipboard-write"] });

type Data = ChartElement["data"];
const SALES = "項目\t売上\t利益\n1月\t10\t4\n2月\t20\t8\n3月\t15\t6";
async function open(page: Page, data: Data): Promise<void> {
  await page.goto(serverURL("playground").replace("?zoom=actual", ""));
  const deck = createEmptyDeck();
  deck.slides = [createSlide("s", [createChart("chart", createFrame(points(280), points(200), points(400), points(280)), data)])];
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
}
const chart = (page: Page) =>
  page.evaluate(() => (window.playground.canvas.editor.deck.slides[0]!.elements[0] as unknown as { data: Data }).data);
const drawn = (page: Page) => page.locator('.pg-canvas .cx-element[data-element-id="chart"]').first();
const area = (page: Page) => page.getByRole("region", { name: "グラフのデータ", exact: true });
const cell = (page: Page, row: number, column: number) => page.getByRole("row").nth(row).locator("> *").nth(column);

test("chart-data-check", async ({ page }) => {
  await open(page, chartFromTsv(SALES, "bar"));
  await drawn(page).dblclick();
  // The table takes its room from the canvas, so that the chart stays in view above it.
  await settled(page);
  const [slide, table] = [(await page.locator(".pg-canvas").boundingBox())!, (await area(page).boundingBox())!];
  expect(slide.y + slide.height).toBeLessThanOrEqual(table.y);
  const bar = drawn(page).locator("svg rect[data-part='series:0']").nth(1);
  const height = async () => (await bar.boundingBox())!.height;
  const before = await height();
  await page.keyboard.type("5");
  await expect.poll(height).not.toBe(before);
  // The arrows go to the neighbor, and typing at the edge adds a category.
  for (const key of ["ArrowDown", "ArrowDown", "ArrowDown", "ArrowLeft"]) await page.keyboard.press(key);
  await page.keyboard.type("4月");
  await page.keyboard.press("Tab");
  await page.keyboard.type("1,200");
  await page.keyboard.press("Enter");
  expect(await chart(page)).toMatchObject({ categories: ["1月", "2月", "3月", "4月"], series: [{ values: [5, 20, 15, 1200] }, {}] });
  // A drag selects a range, which goes through the clipboard of the system.
  await cell(page, 1, 1).hover();
  await page.mouse.down();
  await cell(page, 2, 2).hover();
  await page.mouse.up();
  await page.keyboard.press("Control+c");
  expect(await page.evaluate(() => navigator.clipboard.readText())).toBe("5\t4\n20\t8");
  await cell(page, 3, 1).click();
  await page.keyboard.press("Control+v");
  expect((await chart(page)).series.map(({ values }) => values)).toEqual([
    [5, 20, 5, 20],
    [4, 8, 4, 8],
  ]);
  // A right click opens the menu for the row under the pointer.
  await cell(page, 4, 0).click({ button: "right" });
  await page.getByRole("menuitem", { name: "行を削除", exact: true }).click();
  expect((await chart(page)).categories).toEqual(["1月", "2月", "3月"]);
  await expect(area(page).getByRole("textbox")).toBeFocused();
  // Escape closes the menu first, and then the table.
  await area(page).getByRole("button", { name: "行と列", exact: true }).click();
  await page.keyboard.press("Escape");
  await expect(page.getByRole("menu")).toHaveCount(0);
  await expect(area(page)).toBeVisible();
  await page.keyboard.press("Escape");
  await expect(area(page)).toHaveCount(0);
});

test("a long table keeps its heading and its names in view, and goes to its last row with the keys", async ({ page }) => {
  const rows = Array.from({ length: 1000 }, (_, i) => `${i + 1}日\t${i}`);
  await open(page, chartFromTsv(`項目\t件数\n${rows.join("\n")}`, "line"));
  await drawn(page).dblclick();
  await page.keyboard.press("Control+End");
  await page.keyboard.press("ArrowLeft");
  await expect(area(page).getByRole("textbox")).toHaveAttribute("aria-label", "「件数」、「1000日」");
  await expect(area(page).getByRole("textbox")).toBeInViewport();
  await expect(cell(page, 0, 1)).toBeInViewport();
  await page.keyboard.type("7");
  expect((await chart(page)).series[0]!.values.at(-1)).toBe(7);
});

test("a press on a selected chart chooses one series, whose color the bubble changes", async ({ page }) => {
  await open(page, chartFromTsv(SALES, "bar"));
  const color = page.locator('.pg-bubble [data-control^="extension-series"], .pg-bubble [data-control^="extension-point"]');
  const press = async (part: string, nth = 0) => {
    const box = (await drawn(page).locator(`svg > :not(text)[data-part="${part}"]`).nth(nth).boundingBox())!;
    await page.mouse.click(box.x + box.width / 2, box.y + box.height / 2);
    await settled(page);
  };
  const outline = page.locator(".pg-part-line");
  await press("series:1", 1);
  expect(await page.evaluate(() => window.playground.canvas.state.selection)).toEqual(["chart"]);
  await expect(color).toHaveCount(0);
  await press("series:1", 1);
  await expect(color).toHaveAttribute("aria-label", "利益の色");
  // The key of the legend and one bar for each category.
  await expect(outline).toHaveCount(4);
  const before = await chart(page);
  await color.click();
  const picker = page.locator(".pg-color-picker").last();
  await picker.getByLabel("色コード", { exact: true }).fill("00AA55");
  await page.keyboard.press("Enter");
  await page.keyboard.press("Escape");
  await settled(page);
  expect((await chart(page)).series.map(({ color }) => color)).toEqual([before.series[0]!.color, { kind: "rgb", value: "00AA55" }]);
  // Escape goes back to the whole chart, and the next one gives up the selection.
  await press("series:0", 1);
  await expect(color).toHaveAttribute("aria-label", "売上の色");
  await page.keyboard.press("Escape");
  await expect(color).toHaveCount(0);
  await expect(outline).toHaveCount(0);
  expect(await page.evaluate(() => window.playground.canvas.state.selection)).toEqual(["chart"]);
  await page.keyboard.press("Escape");
  expect(await page.evaluate(() => window.playground.canvas.state.selection)).toEqual([]);
  // A slice of a pie is a part of its own, and a drag of it moves the chart.
  await page.evaluate(() => window.playground.canvas.select(["chart"]));
  await page.locator('.pg-bubble [aria-label="グラフの種類"]').click();
  await page.locator('.pg-bubble-popover [role="option"][aria-label="円"]').click();
  await page.keyboard.press("Escape");
  await settled(page);
  const slice = (await drawn(page).locator('svg path[data-part="point:1"]').boundingBox())!;
  await page.mouse.click(slice.x + slice.width / 2, slice.y + slice.height * 0.7);
  await expect(color).toHaveAttribute("aria-label", "2月の色");
  const frame = () => page.evaluate(() => window.playground.canvas.editor.deck.slides[0]!.elements[0]!.frame.x);
  const x = await frame();
  await page.mouse.move(slice.x + slice.width / 2, slice.y + slice.height * 0.7);
  await page.mouse.down();
  await page.mouse.move(slice.x + slice.width / 2 + 40, slice.y + slice.height * 0.7, { steps: 4 });
  await page.mouse.up();
  expect(await frame()).toBeGreaterThan(x);
  await expect(color).toHaveAttribute("aria-label", "2月の色");
});

test("a press beside a thin line still chooses its series", async ({ page }) => {
  await open(page, chartFromTsv("項目\t売上\n1月\t10\n2月\t10", "line"));
  await page.evaluate(() => window.playground.canvas.select(["chart"]));
  await settled(page);
  const line = (await drawn(page).locator('svg polyline[data-part="series:0"]').boundingBox())!;
  const color = page.locator(".pg-bubble").getByRole("button", { name: "売上の色", exact: true });
  await page.mouse.click(line.x + line.width / 2, line.y + line.height / 2 + 24);
  await expect(color).toHaveCount(0);
  await page.mouse.click(line.x + line.width / 2, line.y + line.height / 2 + 4);
  await expect(color).toBeVisible();
});
