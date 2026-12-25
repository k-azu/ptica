import assert from "node:assert/strict";
import { isDeepStrictEqual } from "node:util";
import type { Browser, Frame, Locator, Page } from "playwright";
import * as vscode from "vscode";

/** How long `until` waits before it fails. Generous, since concurrent checks slow VS Code several times. */
const TIMEOUT_MS = 10_000;
const INTERVAL_MS = 20;

export const sleep = (ms: number) => new Promise<void>((resolve) => setTimeout(resolve, ms));

/** Wait until the check passes, and fail with the message when it does not pass in time. */
export async function until(check: () => unknown, message: string | (() => string)): Promise<void> {
  const deadline = Date.now() + TIMEOUT_MS;
  while (!(await check())) {
    if (Date.now() >= deadline) assert.fail(typeof message === "string" ? message : message());
    await sleep(INTERVAL_MS);
  }
}

/** Wait until the read value deeply equals the expected one, and fail with both values when it does not in time. */
export async function untilEqual<T>(read: () => T | PromiseLike<T>, expected: T, message: string): Promise<void> {
  const deadline = Date.now() + TIMEOUT_MS;
  for (;;) {
    const actual = await read();
    if (isDeepStrictEqual(actual, expected)) return;
    if (Date.now() >= deadline) assert.deepStrictEqual(actual, expected, message);
    await sleep(INTERVAL_MS);
  }
}

/** Wait for a frame of the VS Code window that the test accepts, and return it. Of several, the last one wins. */
export async function findFrame(browser: Browser, accepts: (frame: Frame) => Promise<unknown>, message: string): Promise<Frame> {
  let found: Frame | undefined;
  await until(async () => {
    found = undefined;
    for (const frame of browser.contexts().flatMap((context) => context.pages().flatMap((page) => page.frames())))
      if (await accepts(frame).catch(() => false)) found = frame;
    return found;
  }, message);
  return found!;
}

/** The messages that VS Code itself shows, beside the views of the extension. */
export const vscodeMessages = async (browser: Browser): Promise<string[]> => {
  const pages = browser.contexts().flatMap((context) => context.pages());
  return (
    await Promise.all(pages.map((page) => page.locator(".notifications-toasts .notification-list-item-message").allTextContents()))
  ).flat();
};

/** Closes the messages so far. VS Code keeps one, such as that of an import, for as long as the pointer rests on it. */
export const clearVscodeMessages = () => vscode.commands.executeCommand("notifications.clearAll");

export const hasElement = (selector: string) => async (frame: Frame) => (await frame.locator(selector).count()) > 0;

/** Wait until the visible slide editor of the document with the title takes input, and return its frame. */
export const editorFrame = (browser: Browser, title: string): Promise<Frame> =>
  findFrame(
    browser,
    async (frame) =>
      (await frame.title()) === title &&
      (await frame.evaluate(() => {
        const app = document.getElementById("app");
        return app !== null && !app.inert;
      })) &&
      (await frame.frameElement().then((element) => element.isVisible())),
    `The slide editor of ${title} opens`,
  );

/** The control of a slide editor that has the keyboard: its name, or its class without one. */
export const keyboardOn = (frame: Frame): Promise<string> =>
  frame.evaluate(() => {
    const active = document.activeElement!;
    return document.hasFocus() ? (active.getAttribute("aria-label") ?? active.className) : "nothing in this editor";
  });

/** The name of the slide, which has the keyboard while no text is edited. */
export const SLIDE = "スライド編集領域";

/**
 * Type a path into VS Code's simple file dialog and accept it. When the dialog first lists its starting folder, it
 * writes that folder into the input, and text typed before then can be replaced or end up after the folder. So type
 * only after the list appears.
 */
export async function enterFileDialogPath(page: Page, path: string): Promise<void> {
  const dialog = page.locator(".quick-input-widget");
  const input = dialog.locator("input").first();
  await dialog.getByRole("option").first().waitFor();
  await input.fill(path);
  await input.press("Enter");
  await dialog.waitFor({ state: "hidden" }).catch(async () => assert.fail(`The file dialog stays open with ${await input.inputValue()}`));
}

/**
 * Chooses an item of the menu that the right button opens on an element, through its submenus. A menu also closes when
 * the view loses the focus or changes its size, so the error tells what the view saw since the press, and what it shows.
 */
export async function chooseInMenu(frame: Frame, element: Locator, ...names: string[]): Promise<void> {
  const seen = await frame.evaluateHandle(() => {
    const events: string[] = [];
    const over = new AbortController();
    const start = performance.now();
    for (const type of ["pointerdown", "contextmenu", "focus", "blur", "resize", "wheel", "keydown"])
      window.addEventListener(
        type,
        ({ target }) => {
          // Controls have a focus and a blur of their own.
          if (target === window || !["focus", "blur"].includes(type)) events.push(`${type} at ${Math.round(performance.now() - start)} ms`);
        },
        { capture: true, signal: over.signal },
      );
    return { events, over };
  });
  await element.click({ button: "right" });
  try {
    for (const name of names) await frame.getByRole("menuitem", { name, exact: true }).click({ timeout: TIMEOUT_MS });
  } catch (cause) {
    const items = await frame.getByRole("menuitem").allTextContents();
    const { events } = await seen.evaluate(({ events }) => ({ events }));
    const saw = `${events.join(", ")}; it shows the items ${JSON.stringify(items)}; the keyboard is on ${await keyboardOn(frame)}`;
    throw new Error(`The menu does not offer "${names.join(" › ")}". The view saw ${saw}.`, { cause });
  }
  await seen.evaluate(({ over }) => over.abort());
}
