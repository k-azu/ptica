// @vitest-environment happy-dom

import { ContextMenu } from "@ptica/canvas";
import { afterEach, expect, it } from "vitest";
import { SlideReorder } from "./slide-reorder.ts";

const dispose: (() => void)[] = [];
afterEach(() => {
  for (const fn of dispose.splice(0)) fn();
  document.body.replaceChildren();
});
const key = (value: string) =>
  document.activeElement!.dispatchEvent(new KeyboardEvent("keydown", { key: value, bubbles: true, cancelable: true }));
it("無効な項目を飛ばして移動し、サブメニューとEscapeでフォーカスを戻す", () => {
  const focus = document.createElement("button");
  document.body.append(focus);
  const menu = new ContextMenu(document.body);
  dispose.push(() => menu.dispose());
  let called = 0;
  menu.open(
    [
      { label: "無効", disabled: true },
      { label: "親", children: [{ label: "実行", run: () => called++ }] },
      { label: "末尾", run: () => called++ },
    ],
    { x: 20, y: 20 },
    focus,
    "操作",
  );
  expect(document.activeElement?.textContent).toContain("親");
  key("ArrowRight");
  expect(document.activeElement?.textContent).toBe("実行");
  expect(document.querySelector('[aria-haspopup="menu"]')?.getAttribute("aria-expanded")).toBe("true");
  key("ArrowLeft");
  expect(document.querySelectorAll('[role="menu"]')).toHaveLength(1);
  expect(document.activeElement?.getAttribute("aria-expanded")).toBe("false");
  key("End");
  expect(document.activeElement?.textContent).toBe("末尾");
  key("Escape");
  expect(document.activeElement).toBe(focus);
  expect(document.querySelector('[role="menu"]')).toBeNull();
  expect(called).toBe(0);
  menu.open([{ label: "実行", run: () => called++ }], { x: 20, y: 20 }, focus, "操作");
  (document.activeElement as HTMLButtonElement).click();
  expect(called).toBe(1);
  expect(document.activeElement).toBe(focus);
});
it("外側のホイールと文書の破棄でメニューを閉じ、開く前に発生したscrollでは閉じない", () => {
  const focus = document.createElement("button");
  document.body.append(focus);
  const menu = new ContextMenu(document.body);
  dispose.push(() => menu.dispose());
  menu.open([{ label: "実行" }], { x: 0, y: 0 }, focus, "操作");
  document.dispatchEvent(new Event("scroll"));
  expect(document.querySelector('[role="menu"]')).not.toBeNull();
  document.dispatchEvent(new WheelEvent("wheel"));
  expect(document.querySelector('[role="menu"]')).toBeNull();
  menu.open([{ label: "実行" }], { x: 0, y: 0 }, focus, "操作");
  menu.dispose();
  expect(document.querySelector('[role="menu"]')).toBeNull();
});
it("サムネイル内のスライドDOMを数えず、ドロップを一度だけ確定する", () => {
  const list = document.createElement("nav");
  document.body.append(list);
  list.getBoundingClientRect = () => new DOMRect(0, 0, 200, 500);
  const buttons = ["a", "b", "c"].map((id, i) => {
    const button = document.createElement("button");
    button.className = "pg-thumb";
    button.dataset.slideId = id;
    const rendered = document.createElement("div");
    rendered.dataset.slideId = id;
    button.append(rendered);
    button.getBoundingClientRect = () => new DOMRect(0, i * 100, 160, 90);
    list.append(button);
    return button;
  });
  let enabled = true;
  const moved: [string[], number][] = [];
  const reorder = new SlideReorder(
    list,
    () => enabled,
    (id, index) => moved.push([id, index]),
  );
  dispose.push(() => reorder.dispose());
  const transfer = new DataTransfer();
  const drag = (target: HTMLElement, type: string, y: number) => {
    const event = new MouseEvent(type, { bubbles: true, cancelable: true, clientY: y });
    Object.defineProperty(event, "dataTransfer", { value: transfer });
    return target.dispatchEvent(event);
  };
  drag(buttons[0]!, "dragstart", 40);
  drag(buttons[2]!, "dragover", 280);
  expect(moved).toEqual([]);
  expect(buttons[2]!.dataset.drop).toBe("after");
  drag(buttons[2]!, "drop", 280);
  expect(moved).toEqual([[["a"], 3]]);
  drag(buttons[2]!, "drop", 280);
  expect(moved).toHaveLength(1);
  expect(list.querySelector("[data-drop]")).toBeNull();
  drag(buttons[0]!, "dragstart", 40);
  drag(buttons[0]!, "dragover", 40);
  drag(buttons[0]!, "drop", 40);
  expect(moved).toHaveLength(1);
  drag(buttons[0]!, "dragstart", 40);
  drag(buttons[2]!, "dragover", 280);
  document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", cancelable: true }));
  drag(buttons[2]!, "drop", 280);
  expect(moved).toHaveLength(1);
  enabled = false;
  drag(buttons[0]!, "dragstart", 40);
  drag(buttons[2]!, "dragover", 280);
  drag(buttons[2]!, "drop", 280);
  expect(moved).toHaveLength(1);
});
