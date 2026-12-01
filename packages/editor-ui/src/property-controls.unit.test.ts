import { Window } from "happy-dom";
import { expect, it, vi } from "vitest";
import { decoratePropertyInput, propertyNumber } from "./property-controls.ts";
import { PropertyFields } from "./property-fields.ts";

function setup() {
  const win = new Window();
  const doc = win.document as unknown as Document;
  const fields = new PropertyFields(doc.body);
  return { doc, fields };
}
it("座標は小数1桁で表示し、未編集の値は元の精度で取得する", () => {
  const { doc, fields } = setup();
  const x = fields.input("x", "位置X(cm)", 1.234567, "number");
  fields.input("y", "位置Y(cm)", 2.345678, "number");
  expect(x.value).toBe("1.2");
  expect(fields.number("x")).toBe(1.234567);
  x.value = "1.27";
  x.dispatchEvent(new doc.defaultView!.Event("input", { bubbles: true }));
  expect(fields.number("x")).toBe(1.27);
  expect(fields.number("y")).toBe(2.345678);
  // 表示と同じ値を明示入力した場合は丸めた値を確定する。
  x.value = "1.2";
  expect(propertyNumber(x)).toBe(1.2);
});
it("丸めた未編集の寸法が表示上min未満でも、別の項目を変更できる", () => {
  const { doc, fields } = setup();
  fields.input("width", "横幅(cm)", 0.001, "number").min = "0.00001";
  const y = fields.input("y", "位置Y(cm)", 2, "number");
  const changed = vi.fn();
  fields.onChange(changed);
  y.value = "3";
  y.dispatchEvent(new doc.defaultView!.Event("change", { bubbles: true }));
  expect(changed).toHaveBeenCalledOnce();
  expect(fields.number("width")).toBe(0.001);
});
it("数値のボタンと矢印キーは同じ刻み・上限下限を使い、変更イベントを送る", () => {
  const { doc, fields } = setup();
  const input = fields.input("opacity", "不透明度(%)", 50, "number");
  input.min = "0";
  input.max = "100";
  const change = vi.fn();
  fields.onChange(change);
  doc.querySelector<HTMLButtonElement>('button[aria-label="不透明度(%)を増やす"]')!.click();
  expect(input.value).toBe("51");
  input.dispatchEvent(new doc.defaultView!.KeyboardEvent("keydown", { key: "ArrowDown", shiftKey: true, bubbles: true }));
  expect(input.value).toBe("41");
  input.value = "99";
  input.dispatchEvent(new doc.defaultView!.KeyboardEvent("keydown", { key: "ArrowUp", shiftKey: true, bubbles: true }));
  expect(input.value).toBe("100");
  expect(change).toHaveBeenCalledTimes(3);
  input.disabled = true;
  doc.querySelectorAll<HTMLButtonElement>("button")[1]!.click();
  expect(input.value).toBe("100");
});
it("色スウォッチには現在の色コードを表示し、再装飾で部品を増やさない", () => {
  const { doc, fields } = setup();
  const input = fields.input("color", "色", "#abcdef", "color");
  expect(doc.querySelector(".pg-color-code")?.textContent).toBe("#ABCDEF");
  input.value = "#123456";
  input.dispatchEvent(new doc.defaultView!.Event("change", { bubbles: true }));
  expect(doc.querySelector(".pg-color-code")?.textContent).toBe("#123456");
  decoratePropertyInput(input);
  expect(doc.querySelectorAll(".pg-color-control")).toHaveLength(1);
});
