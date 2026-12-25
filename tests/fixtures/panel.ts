// What a person does in the format panel and its popovers, for the tests that run in happy-dom.

/** The panel, the bubble and the popovers draw again in the frame after a change. */
export const nextFrame = (): Promise<void> => new Promise((resolve) => requestAnimationFrame(() => resolve()));

type Field = HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement;

/** Types a value into a field, chooses it or checks it, and leaves the field. */
export async function setField(field: Field, value: string | boolean): Promise<void> {
  if (typeof value === "boolean") (field as HTMLInputElement).checked = value;
  else field.value = value;
  field.dispatchEvent(new Event("input", { bubbles: true }));
  field.dispatchEvent(new Event("change", { bubbles: true }));
  await nextFrame();
}

const COLOR_PICKER = ".pg-color-picker";
/** The color popovers that are open, the inner one last. */
export const colorPickers = (): HTMLElement[] => [...document.querySelectorAll<HTMLElement>(COLOR_PICKER)];

/** Opens the popover of a field, unless it is open. */
export function openPopover(field: HTMLElement): HTMLElement {
  if (field.getAttribute("aria-expanded") !== "true") field.click();
  return document.getElementById(field.getAttribute("aria-controls")!)!;
}

/** Chooses a kind of fill, such as グラデーション, in the color popover of a field. The popover stays open. */
export async function chooseFillKind(field: HTMLElement, kind: string): Promise<HTMLElement> {
  const picker = openPopover(field);
  [...picker.querySelectorAll<HTMLElement>('[aria-label="塗りの種類"] [role="radio"]')].find((tab) => tab.textContent === kind)!.click();
  await nextFrame();
  return picker;
}

/** Asks for a file for the bullets of the selected text, from the choices of the bullets in the panel. */
export async function askForBulletImage(root: ParentNode): Promise<void> {
  const popover = openPopover(root.querySelector<HTMLElement>('.pg-properties [aria-label="記号の種類・色・開始番号"]')!);
  popover.querySelector<HTMLElement>('[role="radio"][aria-label="画像"]')!.click();
  await nextFrame();
  [...popover.querySelectorAll("button")].find((button) => button.textContent === "画像を選ぶ")!.click();
}

export function press(target: Element, key: string, init: KeyboardEventInit = {}): KeyboardEvent {
  const event = new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true, ...init });
  target.dispatchEvent(event);
  return event;
}

/** Types an opacity in the color popover of a field, and closes it. */
export async function setOpacity(field: HTMLElement, percent: string): Promise<void> {
  const picker = openPopover(field);
  await setField(picker.querySelector<HTMLInputElement>('[aria-label="不透明度(%)"]')!, percent);
  press(picker, "Escape");
  await nextFrame();
}
