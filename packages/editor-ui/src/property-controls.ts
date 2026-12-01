import { COLOR_DISPLAY_EVENT, colorEdit } from "./color-picker.ts";
/** 丸めた表示から、触っていない座標・寸法を文書へ書き戻さない。 */
export function propertyNumber(input: HTMLInputElement): number {
  return Number(input.dataset.displayValue === input.value ? (input.dataset.exactValue ?? input.value) : input.value);
}

const chevron = (doc: Document, up: boolean) => {
  const svg = doc.createElementNS("http://www.w3.org/2000/svg", "svg");
  svg.setAttribute("viewBox", "0 0 12 8");
  svg.setAttribute("aria-hidden", "true");
  const path = doc.createElementNS(svg.namespaceURI, "path");
  path.setAttribute("d", up ? "M3 5 L6 2 L9 5" : "M3 2 L6 5 L9 2");
  path.setAttribute("fill", "none");
  path.setAttribute("stroke", "currentColor");
  path.setAttribute("stroke-width", "1.3");
  svg.append(path);
  return svg;
};

/** 元のinputとchangeイベントを保ち、ホスト・マスター・表セルで同じ操作部品を使う。 */
export function decoratePropertyInput(input: HTMLInputElement): void {
  if (input.dataset.propertyControl || !["color", "number"].includes(input.type)) return;
  input.dataset.propertyControl = "true";
  const doc = input.ownerDocument,
    label = input.getAttribute("aria-label") ?? "値";
  const wrap = doc.createElement("span");
  wrap.className = input.type === "color" ? "pg-color-control" : "pg-number-control";
  input.replaceWith(wrap);
  wrap.append(input);
  if (input.type === "color") {
    const code = doc.createElement("span");
    code.className = "pg-color-code";
    // 複数の要素で色が揃っていないときは「混在」と示し、色を選ぶと全体に適用する。
    const update = () => {
      const mixed = input.dataset.mixed === "true";
      const alpha = Number(input.dataset.colorAlpha ?? 100000);
      const value = `${input.value.toUpperCase()}${alpha < 100000 ? ` ${alpha / 1000}%` : ""}`;
      code.textContent = mixed ? "混在" : input.dataset.empty === "true" ? (input.dataset.colorNone ?? value) : value;
      code.title = code.textContent;
      wrap.toggleAttribute("data-mixed", mixed);
    };
    update();
    const changed = (event: Event) => {
      // 不透明度だけの変更では色は揃わない。
      if (colorEdit(event, input)?.kind !== "alpha") delete input.dataset.mixed;
      update();
    };
    input.addEventListener("input", changed);
    input.addEventListener("change", changed);
    input.addEventListener(COLOR_DISPLAY_EVENT, update);
    wrap.append(code);
    return;
  }
  const precise = Number(input.value);
  if (label.endsWith("(cm)") && Number.isFinite(precise)) {
    input.dataset.exactValue = input.value;
    input.value = precise.toFixed(1);
    input.dataset.displayValue = input.value;
    input.dataset.increment = "0.1";
  }
  input.addEventListener("input", () => {
    delete input.dataset.exactValue;
    delete input.dataset.displayValue;
  });
  const step = (direction: number, large = false) => {
    if (input.disabled || input.readOnly) return;
    const increment = Number(input.dataset.increment ?? (input.step && input.step !== "any" ? input.step : "1"));
    const value = Number(input.value);
    if (!input.value.trim() || !Number.isFinite(value)) return;
    const next = Math.max(
      input.min === "" ? -Infinity : Number(input.min),
      Math.min(input.max === "" ? Infinity : Number(input.max), Number((value + direction * increment * (large ? 10 : 1)).toPrecision(12))),
    );
    if (next === value) return;
    input.value = String(next);
    input.dispatchEvent(new doc.defaultView!.Event("input", { bubbles: true }));
    input.dispatchEvent(new doc.defaultView!.Event("change", { bubbles: true }));
  };
  const buttons = doc.createElement("span");
  buttons.className = "pg-number-steps";
  for (const direction of [1, -1]) {
    const button = doc.createElement("button");
    button.type = "button";
    button.tabIndex = -1;
    button.setAttribute("aria-label", `${label}を${direction === 1 ? "増やす" : "減らす"}`);
    button.title = `${direction === 1 ? "増やす" : "減らす"}（Shiftで10倍）`;
    button.append(chevron(doc, direction === 1));
    button.addEventListener("pointerdown", (event) => event.preventDefault());
    button.addEventListener("click", (event) => {
      event.preventDefault();
      step(direction, event.shiftKey);
    });
    buttons.append(button);
  }
  wrap.append(buttons);
  input.addEventListener("keydown", (event) => {
    if (!event.isComposing && !event.ctrlKey && !event.metaKey && !event.altKey && ["ArrowUp", "ArrowDown"].includes(event.key)) {
      event.preventDefault();
      step(event.key === "ArrowUp" ? 1 : -1, event.shiftKey);
    }
  });
}

export function decoratePropertyControls(root: HTMLElement): void {
  for (const input of root.querySelectorAll<HTMLInputElement>('input[type="number"], input[type="color"]')) decoratePropertyInput(input);
}
