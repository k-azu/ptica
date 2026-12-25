import type { Locator, Page } from "playwright";

/** 折り畳んだコマンドも実際のメニュー操作で開く。操作の結果は各検査で確かめる。 */
export async function revealEditorControl(page: Page, control: Locator): Promise<Locator> {
  if (await control.evaluate((node) => Boolean(node.closest(".pg-slide-panel")))) await pinSlideSidebar(page);
  await revealProperty(control);
  // 書式バブルのメニュー（表の操作など）の中のボタンは、利用者と同じくメニューのボタンで開く。
  const popover = await control.evaluate((node) => {
    const panel = node.closest<HTMLElement>("[popover]");
    return panel && !panel.matches(":popover-open") ? panel.id : undefined;
  });
  if (popover) await page.locator(`[aria-controls="${popover}"]`).click();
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
  return revealProperty(page.getByLabel(label, { exact: true }).and(page.locator(":not(.pg-bubble *)")));
}

/** サムネイルの操作を確かめるときは、マーカーから一覧を開いて固定する。 */
export async function pinSlideSidebar(page: Page): Promise<void> {
  const editor = page.locator(".ptica-editor").first();
  const pin = editor.locator(":scope > .pg-slide-panel .pg-slide-pin");
  if ((await pin.getAttribute("aria-pressed")) === "true") return;
  if (!(await pin.isVisible())) await hoverSlideSidebar(page, editor.locator(":scope > .pg-workspace > .pg-slide-markers"));
  await pin.click();
}

/** Unpins the slide list, which a wide editor opens pinned, and waits until the list closes. */
export async function closeSlideSidebar(page: Page): Promise<void> {
  const editor = page.locator(".ptica-editor").first();
  const panel = editor.locator(":scope > .pg-slide-panel");
  const pin = panel.locator(".pg-slide-pin");
  if ((await pin.getAttribute("aria-pressed")) === "true") await pin.click();
  // An unpinned list stays shown until the pointer leaves it.
  if (await panel.isVisible()) {
    const workspace = (await editor.locator(":scope > .pg-workspace").boundingBox())!;
    await page.mouse.move(workspace.x + workspace.width / 2, workspace.y + workspace.height / 2);
  }
  await panel.waitFor({ state: "hidden" });
}

/** ホバーするとマーカー自身が一覧に覆われるため、実際の座標へカーソルを移して結果を待つ。 */
export async function hoverSlideSidebar(page: Page, marker: Locator): Promise<void> {
  await marker.waitFor({ state: "visible" });
  const bounds = (await marker.boundingBox())!;
  await page.mouse.move(bounds.x + bounds.width / 2, bounds.y + bounds.height / 2);
  await page.locator(".ptica-editor > .pg-slide-panel").first().waitFor({ state: "visible" });
}
