import type { Frame, FrameLocator, Locator, Page } from "playwright";

/** Presses a key on the slide, as for a shortcut that a focused field would take. */
export async function pressOnSlide(page: Page, key: string): Promise<void> {
  await page.locator(".pg-canvas").focus();
  await page.keyboard.press(key);
}
/** 折り畳んだコマンドも実際のメニュー操作で開く。操作の結果は各検査で確かめる。 */
export async function revealEditorControl(page: Page, control: Locator): Promise<Locator> {
  if (await control.evaluate((node) => Boolean(node.closest(".pg-slide-panel")))) await pinSlideSidebar(page);
  await revealProperty(control);
  const menu = await control.evaluate((node) => node.closest<HTMLDetailsElement>("details.pg-menu")?.dataset.commandMenu);
  if (menu) {
    const details = page.locator("details.pg-menu").filter({ has: page.locator(`summary[aria-label="${menu}"]`) });
    if (!(await details.evaluate((node) => (node as HTMLDetailsElement).open))) await details.locator("summary").click();
  }
  return control;
}
export async function clickEditorButton(page: Page, name: string): Promise<void> {
  // 同じ操作がメニューと書式パネル（重なりとグループ）の両方にあるときは、先にあるメニューの操作を使う。
  const control = page.getByRole("button", { name, exact: true, includeHidden: true }).first();
  await (await revealEditorControl(page, control)).click();
}

/** Chooses an operation on the rows and the columns of the selected table from its menu in the bubble. */
export async function clickTableAction(page: Page, name: string): Promise<void> {
  await page.locator('.pg-bubble [aria-label="行と列"]').click();
  await page.locator(".pg-bubble-popover").getByRole("menuitem", { name, exact: true }).click();
}

/** 書式欄の詳細設定（折りたたみ）を、利用者と同じく要約を押して開く。開いた状態は編集画面が覚える。 */
export async function expandPropertyDetails(page: Page, tab?: string): Promise<void> {
  if (tab) await page.getByRole("tab", { name: tab, exact: true }).click();
  // 開くたびに一覧の位置がずれるので、名前で1つずつ開く。
  const names = await page
    .locator(".pg-properties details.pg-details:not([open])")
    .evaluateAll((nodes) => [...new Set(nodes.map((node) => (node as HTMLElement).dataset.details!))]);
  for (const name of names) {
    const summary = page.locator(`.pg-properties details.pg-details[data-details="${name}"]:not([open]) > summary`).first();
    if (await summary.isVisible()) await summary.click();
  }
}
/** 欄が閉じたタブ・詳細の中にあれば、利用者と同じくタブを押し、詳細を開く。 */
export async function revealProperty(control: Locator): Promise<Locator> {
  const tab = await control.evaluate((node) => {
    const panel = node.closest<HTMLElement>("[data-inspector-tab]");
    return panel?.hidden ? panel.dataset.inspectorTab : undefined;
  });
  // 編集の後にパネルを描き直すと、タブの要素とidは作り直される。読み取りから押すまでの間に描き直されても
  // 同じタブを押せるよう、作り直しても変わらないタブの種類で指定する。
  if (tab) await control.page().locator(`.pg-inspector-tabs [role="tab"][data-tab="${tab}"]`).filter({ visible: true }).first().click();
  const closed = await control.evaluate((node) => {
    const details = node.closest("details.pg-details");
    return details && !(details as HTMLDetailsElement).open ? (details as HTMLElement).dataset.details : undefined;
  });
  if (closed) await control.page().locator(`details.pg-details[data-details="${closed}"]:not([open]) > summary`).first().click();
  return control;
}

/** 色のパネルを開いて不透明度を入力し、閉じる。 */
export async function setColorOpacity(page: Page, label: string, value: string): Promise<void> {
  await (await panelField(page, label)).click();
  const input = page.locator(".pg-color-picker").getByLabel("不透明度(%)", { exact: true });
  await input.fill(value);
  await input.press("Enter");
  await page.keyboard.press("Escape");
  await page.evaluate(() => new Promise<void>((resolve) => requestAnimationFrame(() => requestAnimationFrame(() => resolve()))));
}

/** 入力確定だけでサイドバーに反映する。ボタンは押さない。 */
export async function setEditorProperty(page: Page, label: string, value: string): Promise<void> {
  await page.evaluate(() => new Promise<void>((resolve) => requestAnimationFrame(() => resolve())));
  const input = await panelField(page, label);
  if (await input.evaluate((node) => node.tagName === "SELECT")) {
    await input.selectOption(value);
  } else {
    await input.fill(value);
    await input.press("Tab");
  }
  await page.evaluate(() => new Promise<void>((resolve) => requestAnimationFrame(() => resolve())));
}

/** A field of the format panel, in its open tab and fold. The bubble can have a field of the same name. */
export async function panelField(page: Page, label: string): Promise<Locator> {
  return revealProperty(page.getByLabel(label, { exact: true }).and(page.locator(":not(.pg-bubble *, .pg-bubble-popover *)")));
}

/** Resizes the window, and waits until the editor has the layout for the width. */
export async function resizeEditor(page: Page, width: number, height: number): Promise<void> {
  await page.setViewportSize({ width, height });
  await page
    .locator(`.ptica-editor${width <= 900 ? "[data-narrow]" : ":not([data-narrow])"}${width < 640 ? "[data-small]" : ":not([data-small])"}`)
    .first()
    .waitFor();
}

const slidesToggle = (page: Page) => page.locator(".ptica-editor").first().locator(":scope > .pg-header .pg-slides-toggle");

/** Opens the slide list beside the slide, for a check that uses the thumbnails. */
export async function pinSlideSidebar(page: Page): Promise<void> {
  const toggle = slidesToggle(page);
  if ((await toggle.getAttribute("aria-expanded")) === "false") await toggle.click();
}

/** Closes the slide list, which a wide editor opens, or which the pointer over the markers shows. */
export async function closeSlideSidebar(page: Page): Promise<void> {
  const toggle = slidesToggle(page);
  if ((await toggle.getAttribute("aria-expanded")) === "true") await toggle.click();
  await toggle.hover();
  await page.locator(".ptica-editor").first().locator(":scope > .pg-slide-panel").waitFor({ state: "hidden" });
}

/** The button of the right panel, which names what a press does. */
export const panelToggle = (page: Page | Frame | FrameLocator) => page.locator(".pg-panel-toggle").first();

/** Opens the editor of the masters, from the settings of the document in the right panel. */
export async function openMasterEditor(page: Page): Promise<void> {
  const toggle = panelToggle(page);
  if ((await toggle.getAttribute("aria-expanded")) === "false") await toggle.click();
  await page.getByRole("tab", { name: "デザイン", exact: true }).first().click();
  await page.locator('.pg-scope-bar [data-scope="document"]').first().click();
  await page.getByRole("button", { name: "マスター編集", exact: true }).click();
}

/** Runs an item of the context menu of the current slide in the slide list. */
export async function chooseSlideAction(page: Page, name: string): Promise<void> {
  await pinSlideSidebar(page);
  await page.locator(".pg-thumb[aria-current=true]").click({ button: "right" });
  await page.getByRole("menuitem", { name, exact: true }).click();
}

/** Opens the dialog that copies slides from another document. */
export const openSlideImport = (page: Page): Promise<void> => chooseSlideAction(page, "別の文書からスライドを追加");

/** ホバーするとマーカー自身が一覧に覆われるため、実際の座標へカーソルを移して結果を待つ。 */
export async function hoverSlideSidebar(page: Page, marker: Locator): Promise<void> {
  await marker.waitFor({ state: "visible" });
  const bounds = (await marker.boundingBox())!;
  await page.mouse.move(bounds.x + bounds.width / 2, bounds.y + bounds.height / 2);
  await page.locator(".ptica-editor > .pg-slide-panel").first().waitFor({ state: "visible" });
}
