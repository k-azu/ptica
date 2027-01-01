import type { FileChooser, Frame, FrameLocator, Locator, Page } from "playwright";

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
  // The bubble and the panel have some of the same buttons. The first one is that of the menus and the bubble.
  const control = page.getByRole("button", { name, exact: true, includeHidden: true }).first();
  await (await revealEditorControl(page, control)).click();
}

/**
 * Takes a tool of the toolbar, such as 図形, and chooses in its menu by the names there. The person then chooses the place on
 * the slide. A document without slides gets the thing at once.
 */
export async function takeTool(editor: Page | Frame | Locator, tool: string, ...names: string[]): Promise<void> {
  const toolbar = editor.getByRole("toolbar", { name: "挿入ツール", exact: true });
  await toolbar.getByRole("button", { name: tool === "そのほか" ? tool : `${tool}を挿入`, exact: true }).click();
  const menu = editor.locator(".pg-insert-popover, .pg-context-menu");
  for (const name of names)
    await (
      tool === "図形"
        ? // A shape used recently is in the list twice.
          menu.getByRole("button", { name: `${name}を挿入`, exact: true }).first()
        : menu
            .getByRole("option", { name, exact: true })
            .or(menu.getByRole("menuitem", { name, exact: true }))
            .or(menu.getByRole("button", { name, exact: true }))
    ).click();
}
/** Puts what a tool offers on the slide, in a free place near the middle. */
export async function insertWithTool(page: Page, tool: string, ...names: string[]): Promise<void> {
  await takeTool(page, tool, ...names);
  await page.keyboard.press("Enter");
}
/** Puts an image from a file on the slide, in a free place near the middle. */
export async function insertImageFile(
  page: Page,
  file: Parameters<FileChooser["setFiles"]>[0],
  editor: Page | Frame | Locator = page,
): Promise<void> {
  const choosing = page.waitForEvent("filechooser");
  await takeTool(editor, "画像");
  await (await choosing).setFiles(file);
  // The browser reads the file first.
  await editor.locator(".pg-stage[data-placing]").waitFor();
  await page.keyboard.press("Enter");
}

/** Runs an item of the menu of the selection, through the bubble. The names of its submenus come first. */
export async function chooseFromMenu(page: Page, ...names: string[]): Promise<void> {
  await page.locator('.pg-bubble [aria-label="そのほか"]').click();
  for (const name of names) await page.getByRole("menuitem", { name, exact: true }).click();
}

/** Chooses an operation on the rows and the columns of the selected table from its menu in the bubble. */
export async function clickTableAction(page: Page, name: string): Promise<void> {
  await page.locator('.pg-bubble [aria-label="行と列"]').click();
  await page.locator(".pg-bubble-popover").getByRole("menuitem", { name, exact: true }).click();
}

/** Pastes a range of a spreadsheet into the data of the selected chart, which opens under the canvas, and closes it. */
export async function pasteChartData(page: Page, range: string): Promise<void> {
  const area = page.getByRole("region", { name: "グラフのデータ", exact: true });
  if (!(await area.isVisible())) await page.locator('.pg-bubble [aria-label="データを編集"]').click();
  await area.getByRole("textbox").evaluate((field, text) => {
    const clipboardData = new DataTransfer();
    clipboardData.setData("text/plain", text);
    field.dispatchEvent(new ClipboardEvent("paste", { clipboardData, bubbles: true, cancelable: true }));
  }, range);
  await area.getByRole("button", { name: "完了", exact: true }).click();
  await settled(page);
}

/** Opens the closed sections and folds of the format panel, as a person does with their titles. The editor remembers them. */
export async function expandPropertyDetails(page: Page): Promise<void> {
  // Opening one can draw the panel again, so each is found by its name.
  const sections = await page
    .locator('.pg-properties .pg-section-head[aria-expanded="false"]')
    .evaluateAll((heads) => heads.map((head) => head.closest<HTMLElement>("[data-section]")!.dataset.section!));
  for (const name of sections) await openSection(page, name);
  const folds = await page
    .locator(".pg-properties details.pg-details:not([open])")
    .evaluateAll((nodes) => [...new Set(nodes.map((node) => (node as HTMLElement).dataset.details!))]);
  for (const name of folds) {
    const summary = page.locator(`.pg-properties details.pg-details[data-details="${name}"]:not([open]) > summary`).first();
    if (await summary.isVisible()) await summary.click();
  }
}

/** Opens a section of the format panel by its title when it is closed. */
export async function openSection(page: Page, id: string): Promise<void> {
  const head = page.locator(`.pg-properties [data-section="${id}"] .pg-section-head`).first();
  if ((await head.getAttribute("aria-expanded")) === "false") await head.click();
}

/** Opens the section and the fold of a control when they are closed. */
export async function revealProperty(control: Locator): Promise<Locator> {
  const closed = await control.evaluate((node) => {
    const section = node.closest<HTMLElement>("[data-section]");
    const details = node.closest<HTMLDetailsElement>("details.pg-details");
    return {
      section: section?.querySelector('.pg-section-head[aria-expanded="false"]') ? section.dataset.section : undefined,
      details: details && !details.open ? details.dataset.details : undefined,
    };
  });
  if (closed.section) await openSection(control.page(), closed.section);
  if (closed.details)
    await control.page().locator(`details.pg-details[data-details="${closed.details}"]:not([open]) > summary`).first().click();
  return control;
}

/** Waits until the panel has drawn itself again after a change. */
export const settled = (page: Page): Promise<void> =>
  page.evaluate(() => new Promise<void>((resolve) => requestAnimationFrame(() => requestAnimationFrame(() => resolve()))));

/** Opens the popover that a field of the panel has for its settings, and returns it. */
export async function openFields(page: Page, label: string): Promise<Locator> {
  await (await panelField(page, label)).click();
  const popover = page.locator(".pg-fields-popover").last();
  await popover.waitFor();
  return popover;
}

/** Opens the popover of a color field, and returns it. */
export async function openColor(page: Page, label: string): Promise<Locator> {
  await (await panelField(page, label)).click();
  const picker = page.locator(".pg-color-picker").last();
  await picker.waitFor();
  return picker;
}

/** Sets the opacity in the popover of a color field, and closes it. */
export async function setColorOpacity(page: Page, label: string, value: string): Promise<void> {
  const input = (await openColor(page, label)).getByLabel("不透明度(%)", { exact: true });
  await input.fill(value);
  await input.press("Enter");
  await page.keyboard.press("Escape");
  await settled(page);
}

/** Sets a color by its code in the popover of a color field, and closes it. */
export async function setColorCode(page: Page, label: string, code: string): Promise<void> {
  const picker = await openColor(page, label);
  await picker.getByLabel("色コード", { exact: true }).fill(code);
  await page.keyboard.press("Enter");
  await page.keyboard.press("Escape");
  await settled(page);
}

/** Chooses a kind of fill in the popover of a fill field, and leaves the popover open. */
export async function chooseFillKind(page: Page, label: string, kind: string): Promise<Locator> {
  const picker = await openColor(page, label);
  await picker.getByRole("radio", { name: kind, exact: true }).click();
  await settled(page);
  return page.locator(".pg-color-picker").last();
}

/** Enters a value in a field of the format panel, which applies it without a button. */
export async function setEditorProperty(page: Page, label: string, value: string): Promise<void> {
  await settled(page);
  const input = await panelField(page, label);
  if (await input.evaluate((node) => node.tagName === "SELECT")) {
    await input.selectOption(value);
  } else {
    await input.fill(value);
    await input.press("Tab");
  }
  await settled(page);
}

/** Chooses a font that this computer has, since a field does not offer the others. Another one than now, if there is one. */
export async function chooseOfferedFont(field: Locator): Promise<void> {
  await field.and(field.page().locator('[aria-busy="false"]')).waitFor({ state: "attached" });
  const { value, offered } = await field.evaluate((node) => {
    const select = node as HTMLSelectElement;
    return { value: select.value, offered: [...select.options].filter((option) => !option.disabled).map((option) => option.value) };
  });
  const named = offered.filter((other) => other && !other.startsWith("+"));
  await field.selectOption(named.find((other) => other !== value) ?? value);
  await settled(field.page());
}

/** A field of the format panel, in its open section and fold. The bubble and a menu can have a field of the same name. */
export async function panelField(page: Page, label: string): Promise<Locator> {
  return revealProperty(page.getByLabel(label, { exact: true }).and(page.locator(":not(.pg-bubble *, .pg-bubble-popover *, .pg-menu *)")));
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

/**
 * Shows the master of the slide in its place, from the settings of the document in the right panel. A document without
 * masters gets the standard one.
 */
export async function editMaster(page: Page): Promise<void> {
  const toggle = panelToggle(page);
  if ((await toggle.getAttribute("aria-expanded")) === "false") await toggle.click();
  await page.getByRole("tab", { name: "デザイン", exact: true }).first().click();
  await page.locator('.pg-scope-bar [data-scope="document"]').first().click();
  await page
    .getByRole("button", { name: "マスターを編集", exact: true })
    .or(page.getByRole("button", { name: "標準マスターを追加", exact: true }))
    .click();
}

/** A master or a layout in the list that takes the place of the slide list, by its name. */
export const designThumb = (page: Page, name: string) =>
  page
    .locator(".pg-design")
    .filter({ has: page.locator(".pg-design-name").getByText(name, { exact: true }) })
    .locator(".pg-thumb");

/** Runs an item of the menu that adds masters, while a master or a layout shows. */
export async function addMaster(page: Page, name: string): Promise<void> {
  await clickEditorButton(page, "マスターを追加");
  await page.getByRole("menuitem", { name, exact: true }).click();
}

/** Shows the slide from before again. */
export const leaveMasters = (page: Page) => page.getByRole("button", { name: "編集に戻る", exact: true }).click();

/** Runs an item of the context menu of the current slide in the slide list, through its submenus. */
export async function chooseSlideAction(page: Page, ...names: string[]): Promise<void> {
  await pinSlideSidebar(page);
  await page.locator(".pg-thumb[aria-current=true]").click({ button: "right" });
  for (const name of names) await page.getByRole("menuitem", { name, exact: true }).click();
}

/** Opens the pictures of the layouts to add a slide, and chooses the first one with a name. */
export async function addSlideWithLayout(page: Page, layout: string): Promise<void> {
  await clickEditorButton(page, "レイアウトから追加");
  await page
    .getByRole("dialog", { name: "レイアウトから追加", exact: true })
    .getByRole("radio", { name: layout, exact: true })
    .first()
    .click();
}

/** Starts a section at a slide of the list, with a name. */
export async function startSection(page: Page, slide: Locator, name: string): Promise<void> {
  await slide.click({ button: "right" });
  await page.getByRole("menuitem", { name: "ここからセクション", exact: true }).click();
  await page.getByRole("textbox", { name: "セクション名", exact: true }).fill(name);
  await page.keyboard.press("Enter");
}

/** ホバーするとマーカー自身が一覧に覆われるため、実際の座標へカーソルを移して結果を待つ。 */
export async function hoverSlideSidebar(page: Page, marker: Locator): Promise<void> {
  await marker.waitFor({ state: "visible" });
  const bounds = (await marker.boundingBox())!;
  await page.mouse.move(bounds.x + bounds.width / 2, bounds.y + bounds.height / 2);
  await page.locator(".ptica-editor > .pg-slide-panel").first().waitFor({ state: "visible" });
}
