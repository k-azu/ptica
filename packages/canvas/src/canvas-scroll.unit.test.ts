// @vitest-environment happy-dom
import { afterEach, expect, it, vi } from "vitest";
import { CanvasScroll } from "./canvas-scroll.ts";

const instances: CanvasScroll[] = [];
afterEach(() => {
  for (const item of instances.splice(0)) item.dispose();
  document.body.replaceChildren();
});
function setup(height = 1000, client = 400) {
  const surface = document.createElement("div");
  document.body.append(surface);
  Object.defineProperties(surface, { scrollHeight: { value: height }, clientHeight: { value: client } });
  const allowed = vi.fn(() => true);
  const move = vi.fn((_direction: -1 | 1) => true);
  const scroll = new CanvasScroll(surface, allowed, move);
  instances.push(scroll);
  let time = 1000;
  const wheel = (deltaY: number, options: WheelEventInit = {}, target: Element = surface, elapsed = 20) => {
    time += elapsed;
    const event = new WheelEvent("wheel", { deltaY, bubbles: true, cancelable: true, ...options });
    // happy-domのWheelEventはMouseEventの修飾キーをまだ取り込まない。
    for (const key of ["ctrlKey", "metaKey", "altKey", "shiftKey"] as const)
      Object.defineProperty(event, key, { value: options[key] ?? false });
    Object.defineProperty(event, "timeStamp", { value: time });
    target.dispatchEvent(event);
    return event;
  };
  return { surface, move, allowed, scroll, wheel };
}
it("内部をスクロールできる間は移動せず、上下端から追加操作したときだけ切り替える", () => {
  const { surface, move, wheel } = setup();
  expect(wheel(500).defaultPrevented).toBe(false);
  expect(move).not.toHaveBeenCalled();
  surface.scrollTop = 600;
  expect(wheel(40).defaultPrevented).toBe(true);
  expect(move).not.toHaveBeenCalled();
  wheel(40);
  expect(move).toHaveBeenCalledExactlyOnceWith(1);
  surface.scrollTop = 0;
  wheel(-80, {}, surface, 300);
  expect(move).toHaveBeenLastCalledWith(-1);
});
it("全体が収まる表示でも移動でき、慣性の間は次のスライドをスクロールしたり飛ばしたりしない", () => {
  const { surface, move, wheel } = setup(400, 400);
  wheel(120);
  for (let i = 0; i < 20; i++) expect(wheel(120).defaultPrevented).toBe(true);
  expect(move).toHaveBeenCalledTimes(1);
  wheel(120, {}, surface, 300);
  expect(move).toHaveBeenCalledTimes(2);
});
it("行・ページ単位を扱い、小さい揺れや方向を反転する動きは蓄積しない", () => {
  const { surface, move, wheel } = setup(400, 400);
  wheel(30);
  wheel(-30);
  expect(move).not.toHaveBeenCalled();
  wheel(5, { deltaMode: 1 }, surface, 300);
  expect(move).toHaveBeenLastCalledWith(1);
  wheel(-1, { deltaMode: 2 }, surface, 300);
  expect(move).toHaveBeenLastCalledWith(-1);
});
it("拡大・横スクロール・入力欄・独自UI・内側のスクロールは奪わない", () => {
  const { surface, move, wheel } = setup(400, 400);
  for (const options of [{ ctrlKey: true }, { metaKey: true }, { altKey: true }, { shiftKey: true }, { deltaX: 200 }])
    expect(wheel(120, options).defaultPrevented).toBe(false);
  for (const tag of ["input", "textarea", "select", "button"]) {
    const child = document.createElement(tag);
    surface.append(child);
    expect(wheel(120, {}, child).defaultPrevented).toBe(false);
  }
  for (const attributes of [{ contenteditable: "true" }, { "data-custom-interactive": "true" }]) {
    const child = document.createElement("div");
    for (const [name, value] of Object.entries(attributes)) child.setAttribute(name, value);
    surface.append(child);
    expect(wheel(120, {}, child).defaultPrevented).toBe(false);
  }
  const inner = document.createElement("div");
  inner.style.overflowY = "auto";
  Object.defineProperties(inner, { scrollHeight: { value: 500 }, clientHeight: { value: 100 } });
  surface.append(inner);
  expect(wheel(120, {}, inner).defaultPrevented).toBe(false);
  surface.addEventListener("wheel", (event) => event.preventDefault(), { capture: true, once: true });
  wheel(120);
  expect(move).not.toHaveBeenCalled();
});
it("IME変換中などの禁止状態と破棄後は移動しない", () => {
  const { allowed, move, scroll, wheel } = setup(400, 400);
  allowed.mockReturnValue(false);
  expect(wheel(120).defaultPrevented).toBe(false);
  allowed.mockReturnValue(true);
  scroll.dispose();
  expect(wheel(120).defaultPrevented).toBe(false);
  expect(move).not.toHaveBeenCalled();
});
it("先頭・末尾で移動できない操作は、逆方向への移動をロックしない", () => {
  const { move, wheel } = setup(400, 400);
  move.mockReturnValueOnce(false);
  wheel(-120);
  wheel(120);
  expect(move.mock.calls).toEqual([[-1], [1]]);
});
