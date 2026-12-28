import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextRun,
} from "@ptica/extension-office/model";
import { unzipSync } from "fflate";
import type { Page } from "playwright";
import { expect } from "playwright/test";
import { PNG } from "pngjs";
import { serverURL, test } from "../../playwright/fixtures.ts";

const COLORS = ["FF0000", "00FF00", "0000FF", "FFFF00"];
const menu = (page: Page) => page.locator('[data-command-menu="書き出す"]');

/** Exports with an item of the menu. Returns the file and the texts that the button showed. */
async function exported(page: Page, item: string) {
  await menu(page)
    .locator("summary .pg-button-label")
    .evaluate((label) => {
      const shown: string[] = [];
      const observer = new MutationObserver(() => shown.push(label.textContent!));
      observer.observe(label, { childList: true, characterData: true, subtree: true });
      Object.assign(window, { shownLabels: shown });
    });
  const download = page.waitForEvent("download");
  await menu(page).locator("summary").click();
  await menu(page).getByRole("button", { name: item, exact: true }).click();
  const file = await download;
  await expect(menu(page).locator("summary")).toHaveAccessibleName("書き出す");
  const labels = await page.evaluate(() => (window as unknown as { shownLabels: string[] }).shownLabels);
  return { name: file.suggestedFilename(), data: new Uint8Array(readFileSync(await file.path())), labels: [...new Set(labels)] };
}

test("export-check", async ({ page }) => {
  await page.goto(serverURL("playground"));
  const deck = createEmptyDeck();
  deck.slides = COLORS.map((value, index) => {
    const fill = { kind: "solid", color: { kind: "rgb", value } } as const;
    const shape = createShape(`shape-${index}`, "rect", createFrame(0, 0, deck.slideSize.cx, deck.slideSize.cy), {
      name: `Shape ${index}`,
      fill,
      line: { kind: "none" },
    });
    return createSlide(`s${index}`, [shape]);
  });
  deck.slides[1]!.hidden = true;
  const font = { kind: "name", value: "No Such Font" } as const;
  const shape = deck.slides[2]!.elements[0]!;
  assert.ok(shape.type === "shape");
  shape.text = createTextBody([createParagraph([createTextRun("A", { fonts: { latin: font, eastAsian: font } })])]);
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  const notice = page.locator(".pg-notice-text");

  const pictures = await exported(page, "PNG　非表示を除く3枚");
  assert.equal(pictures.name, "slides.zip");
  assert.deepEqual(pictures.labels, ["書き出し中", "書き出し中 1 / 3", "書き出し中 2 / 3", "書き出し中 3 / 3", "書き出す"]);
  const entries = unzipSync(pictures.data);
  assert.deepEqual(Object.keys(entries), ["slide-1.png", "slide-3.png", "slide-4.png"], "a skipped slide is left out");
  assert.deepEqual(
    Object.values(entries).map((data) => {
      const image = PNG.sync.read(Buffer.from(data));
      assert.equal(image.width, 1280);
      return [...image.data.subarray(0, 3)].map((value) => value.toString(16).padStart(2, "0").toUpperCase()).join("");
    }),
    [COLORS[0], COLORS[2], COLORS[3]],
  );
  await expect(notice).toHaveText("PNG を書き出しました");

  const pdf = await exported(page, "PDF　非表示を除く3枚");
  assert.equal(pdf.name, "slides.pdf");
  assert.deepEqual(pdf.labels, pictures.labels);
  await menu(page).locator("summary").click();
  await menu(page).getByRole("button", { name: "非表示のスライドも含める", exact: true }).click();
  await expect(menu(page).getByRole("button", { name: "PDF　全スライド", exact: true })).toBeVisible();
  await menu(page).locator("summary").click();
  const every = await exported(page, "PNG　全スライド");
  assert.deepEqual(Object.keys(unzipSync(every.data)), ["slide-1.png", "slide-2.png", "slide-3.png", "slide-4.png"]);
  const everyPage = await exported(page, "PDF　全スライド");
  assert.equal(everyPage.labels.at(-2), "書き出し中 4 / 4");
  await expect(notice).toHaveText("PDF を書き出しました");

  const pptx = await exported(page, "PowerPoint（.pptx）");
  assert.match(pptx.name, /\.pptx$/);
  assert.deepEqual(pptx.labels, ["書き出し中", "書き出す"], "a PPTX has no number to show");
  await expect(notice).toHaveText("PowerPoint を書き出しました。再現できなかったもの 1 件");
  await page.getByRole("button", { name: "一覧を見る", exact: true }).click();
  const report = page.getByRole("region", { name: "再現できなかったもの　1 件", exact: true });
  const row = report.getByRole("button", { name: /^スライド 3\s図形「A」/ });
  await expect(row).toBeFocused();
  await row.press("Enter");
  assert.deepEqual(
    await page.evaluate(() => {
      const { slideId, selection } = window.playground.canvas.state;
      return { slideId, selection };
    }),
    { slideId: "s2", selection: ["shape-2"] },
  );
  await expect(report).toBeVisible();
  await page.keyboard.press("Escape");
  await expect(report).toHaveCount(0);
});
