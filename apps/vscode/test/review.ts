import assert from "node:assert/strict";
import { join } from "node:path";
import type { Frame } from "playwright";
import type { ScenarioDocument } from "./scenario-document.ts";

/** The zoom of the focus view, which scales the slide and the rings around changed elements. */
async function focusZoom(frame: Frame): Promise<number> {
  return Number(
    await frame
      .locator(".pg-review-layer[data-active]")
      .evaluate((layer) => (layer as HTMLElement).style.getPropertyValue("--pg-review-zoom")),
  );
}

/** The ring around the first changed element of the visible side, as its style and its spread in CSS pixels. */
async function ring(frame: Frame): Promise<{ shown: boolean; spread: number }> {
  return frame
    .locator(".pg-review-layer[data-active] .pg-review-changed")
    .first()
    .evaluate((node) => {
      const shadow = getComputedStyle(node).boxShadow;
      return { shown: shadow !== "none", spread: Number.parseFloat(shadow.split(" ").at(-1)!) };
    });
}

/** Whether the visible slide, or its changed elements with `changes`, lie whole in the focus view. */
function inView(frame: Frame, changes = false): Promise<boolean> {
  return frame.evaluate((changes) => {
    const view = document.querySelector(".pg-review-viewport")!.getBoundingClientRect();
    const targets = changes
      ? [...document.querySelectorAll(".pg-review-layer[data-active] .pg-review-changed")]
      : [document.querySelector(".pg-review-page")!];
    return targets.every((target) => {
      const rect = target.getBoundingClientRect();
      return (
        rect.left >= view.left - 0.5 && rect.top >= view.top - 0.5 && rect.right <= view.right + 0.5 && rect.bottom <= view.bottom + 0.5
      );
    });
  }, changes);
}

/**
 * Check that the review shows a changed slide large. The view zooms, switches sides in place, hides the rings around
 * changed elements, and keeps its state while a document update draws the proposal again. The review of `doc` must be
 * open on a proposal that adds an element to the first slide.
 */
export async function checkReviewFocus(frame: Frame, doc: ScenarioDocument): Promise<void> {
  const page = frame.page(),
    keyboard = page.keyboard;
  const after = frame.locator('.pg-review-slide[data-review-side="after"]').first();
  const width = () => after.evaluate((node) => node.getBoundingClientRect().width);
  // The list scales its slides to the size of the view.
  const size = page.viewportSize()!;
  const listWidth = await width();
  await page.setViewportSize({ width: size.width + 600, height: size.height + 300 });
  await frame.waitForFunction(
    (listWidth) => document.querySelector('.pg-review-slide[data-review-side="after"]')!.getBoundingClientRect().width > listWidth + 100,
    listWidth,
  );
  await page.setViewportSize(size);
  await frame.waitForFunction(
    (listWidth) =>
      Math.abs(document.querySelector('.pg-review-slide[data-review-side="after"]')!.getBoundingClientRect().width - listWidth) < 1,
    listWidth,
  );

  await after.click();
  const view = frame.locator(".pg-review-viewport");
  await view.waitFor({ state: "visible" });
  assert.equal(await frame.locator(".pg-review-row").first().isVisible(), false, "The focus view replaces the list");
  const menu = frame.getByRole("combobox", { name: "表示倍率", exact: true });
  assert.equal(await menu.inputValue(), "fit");
  assert.ok(await inView(frame), "A fitted slide lies whole in the view");
  const fitted = await focusZoom(frame);
  await page.screenshot({ path: join(process.env.PTICA_ROOT!, "out/vscode-review-focus.png") });

  await keyboard.press("+");
  const larger = await focusZoom(frame);
  assert.ok(larger > fitted, `+ zooms in: ${fitted} -> ${larger}`);
  assert.equal(await menu.inputValue(), String(larger));
  let shown = await ring(frame);
  assert.ok(shown.shown && Math.abs(shown.spread * larger - 2) < 0.05, `The ring stays 2px wide on screen: ${shown.spread} at ${larger}`);

  await keyboard.press("h");
  assert.equal((await ring(frame)).shown, false, "H hides the rings");
  const toggle = frame.getByRole("button", { name: "変更箇所の枠", exact: true });
  assert.equal(await toggle.getAttribute("aria-pressed"), "false");
  await toggle.click();
  assert.equal((await ring(frame)).shown, true, "The button shows the rings again");
  assert.equal(await toggle.getAttribute("aria-pressed"), "true");

  await frame.getByRole("button", { name: "変更箇所へズーム", exact: true }).click();
  const changes = await focusZoom(frame);
  assert.ok(changes > fitted, `Zooming to the changes enlarges them: ${changes}`);
  assert.ok(await inView(frame, true), "The changed elements lie whole in the view");
  shown = await ring(frame);
  assert.ok(Math.abs(shown.spread * changes - 2) < 0.05, `The ring stays 2px wide on screen: ${shown.spread} at ${changes}`);
  await page.screenshot({ path: join(process.env.PTICA_ROOT!, "out/vscode-review-changes.png") });

  // Space switches sides without moving the view.
  const scroll = () => view.evaluate((node) => [node.scrollLeft, node.scrollTop]);
  const position = await scroll();
  const sides = frame.getByRole("group", { name: "表示する版", exact: true });
  await view.focus();
  await keyboard.press("Space");
  assert.equal(await sides.getByRole("button", { name: "変更前", exact: true }).getAttribute("aria-pressed"), "true");
  assert.deepEqual(await scroll(), position);
  assert.equal(await focusZoom(frame), changes);
  await keyboard.press("Space");
  assert.equal(await sides.getByRole("button", { name: "変更後", exact: true }).getAttribute("aria-pressed"), "true");

  // A document update draws the proposal again in the same view. The update changes a setting of the whole document:
  // the host replaces a slide whose properties change, which would put the proposal for that slide in conflict.
  const original = doc.deck;
  const updated = doc.deck;
  updated.strictFirstAndLastChars = !(original.strictFirstAndLastChars ?? true);
  for (const deck of [updated, original]) {
    await view.evaluate((node) => {
      node.dataset.previous = "";
    });
    doc.replace(deck);
    // Until the host prepares the proposal for the new version, a redraw can show it in conflict with only its before
    // side. The view returns to the after side when the proposal is ready again.
    await frame
      .waitForFunction(
        () => {
          const shown = [...document.querySelectorAll<HTMLButtonElement>(".pg-review-sides button")].find(
            (b) => b.textContent === "変更後",
          );
          return document.querySelector(".pg-review-viewport:not([data-previous])") && shown?.getAttribute("aria-pressed") === "true";
        },
        undefined,
        { timeout: 10_000 },
      )
      .catch(async (error: unknown) =>
        assert.fail(
          `The redrawn review shows the after side again: ${await frame.locator(".pg-review-header p").textContent()} (${String(error)})`,
        ),
      );
    assert.equal(await focusZoom(frame), changes, "The redrawn view keeps the zoom");
    assert.deepEqual(await scroll(), position, "The redrawn view keeps the scroll position");
  }

  await keyboard.press("Escape");
  await view.waitFor({ state: "detached" });
  assert.ok(await after.isVisible(), "Escape returns to the list");
  assert.equal(await after.evaluate((node) => node === document.activeElement), true, "The list focuses the slide that was shown");
  assert.ok(Math.abs((await width()) - listWidth) < 1);
}
