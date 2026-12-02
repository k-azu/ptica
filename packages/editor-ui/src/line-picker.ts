import type { LineEnd } from "@ptica/core/schema";

const steps = [
  ["sm", "小", 2 / 3],
  ["med", "中", 1],
  ["lg", "大", 5 / 3],
] as const;
export const lineEndSizes = steps.flatMap(([width, w, scaleY]) =>
  steps.map(([length, l, scaleX]) => ({ value: `${width}-${length}`, label: `幅${w}・長さ${l}`, width, length, scaleX, scaleY })),
);

const NS = "http://www.w3.org/2000/svg";
let nextId = 0;

/** 線種と線端を、選択前にも向きが分かる見本で表示する。 */
export function linePreview(doc: Document, value: string, kind: "dash" | "headEnd" | "tailEnd", scaleX = 1, scaleY = 1): SVGSVGElement {
  const svg = doc.createElementNS(NS, "svg");
  svg.setAttribute("viewBox", "0 -2 64 24");
  svg.setAttribute("aria-hidden", "true");
  const path = (d: string, fill = "none") => {
    const p = doc.createElementNS(NS, "path");
    p.setAttribute("d", d);
    p.setAttribute("fill", fill);
    p.setAttribute("stroke", "currentColor");
    p.setAttribute("stroke-width", "1.5");
    svg.append(p);
    return p;
  };
  // No dash, as when the dashes of several lines differ, leaves the sample empty instead of suggesting a solid line.
  if (kind === "dash" && !value) return svg;
  const line = path("M5 10H59");
  if (kind === "dash") {
    const dash =
      ({ solid: "", dash: "8 4", sysDot: "1 3", sysDash: "4 3", dashDot: "8 3 1 3", lgDash: "14 4" } as Record<string, string>)[value] ??
      "";
    if (dash) line.setAttribute("stroke-dasharray", dash);
  } else if (value !== "none") {
    const inset = value === "oval" || value === "diamond" ? 6 * scaleX : 2 * scaleX;
    line.setAttribute("d", kind === "headEnd" ? `M${5 + inset} 10H59` : `M5 10H${59 - inset}`);
    let marker: SVGElement;
    if (value === "oval") {
      marker = doc.createElementNS(NS, "ellipse");
      marker.setAttribute("cx", "53");
      marker.setAttribute("cy", "10");
      marker.setAttribute("rx", "5");
      marker.setAttribute("ry", "5");
      marker.setAttribute("fill", "currentColor");
      svg.append(marker);
    } else
      marker = path(
        (
          {
            triangle: "M48 4L59 10L48 16Z",
            arrow: "M48 4L59 10L48 16L48 14.4L56 10L48 5.6Z",
            stealth: "M47 4L59 10L47 16L50 10Z",
            diamond: "M47 10L53 4L59 10L53 16Z",
          } as Record<string, string>
        )[value] ?? "",
        "currentColor",
      );
    marker.setAttribute("stroke", "none");
    const flip = kind === "headEnd" ? "translate(64 0) scale(-1 1) " : "";
    const scale = scaleX === 1 && scaleY === 1 ? "" : `translate(59 10) scale(${scaleX} ${scaleY}) translate(-59 -10)`;
    if (flip || scale) marker.setAttribute("transform", `${flip}${scale}`.trim());
  }
  return svg;
}

/** ネイティブselectを値の受け渡しに残し、候補にはSVGと名称を並べる。 */
export function linePicker(select: HTMLSelectElement, kind: "dash" | "headEnd" | "tailEnd", endType?: LineEnd["type"]): void {
  const doc = select.ownerDocument,
    label = select.getAttribute("aria-label")!;
  const preview = (value: string) => {
    if (!endType) return linePreview(doc, value, kind);
    const size = lineEndSizes.find((size) => size.value === value);
    return linePreview(doc, endType, kind, size?.scaleX, size?.scaleY);
  };
  const wrap = doc.createElement("span");
  wrap.className = "pg-line-control";
  select.replaceWith(wrap);
  wrap.append(select);
  select.hidden = true;
  select.setAttribute("aria-label", `${label}の値`);
  const trigger = doc.createElement("button");
  trigger.type = "button";
  trigger.className = "pg-line-trigger";
  trigger.setAttribute("role", "combobox");
  trigger.setAttribute("aria-label", label);
  trigger.setAttribute("aria-haspopup", "listbox");
  trigger.setAttribute("aria-expanded", "false");
  const panel = doc.createElement("div");
  panel.className = "pg-line-options";
  panel.setAttribute("popover", "auto");
  panel.setAttribute("role", "listbox");
  panel.setAttribute("aria-label", `${label}の候補`);
  panel.id = `ptica-line-options-${++nextId}`;
  trigger.setAttribute("aria-controls", panel.id);
  const close = () => {
    if (panel.matches(":popover-open")) panel.hidePopover();
    trigger.setAttribute("aria-expanded", "false");
  };
  const update = () => {
    const text = doc.createElement("span");
    text.textContent = select.selectedOptions[0]?.textContent ?? "";
    trigger.replaceChildren(preview(select.value), text);
    trigger.title = text.textContent;
    for (const button of panel.querySelectorAll<HTMLButtonElement>("button"))
      button.setAttribute("aria-selected", String(button.dataset.value === select.value));
  };
  const open = () => {
    if (panel.matches(":popover-open")) {
      close();
      return;
    }
    panel.showPopover();
    const bounds = trigger.getBoundingClientRect(),
      rect = panel.getBoundingClientRect(),
      win = doc.defaultView!;
    panel.style.left = `${Math.max(8, Math.min(bounds.left, win.innerWidth - rect.width - 8))}px`;
    panel.style.top = `${Math.max(8, Math.min(bounds.bottom + 4, win.innerHeight - rect.height - 8))}px`;
    trigger.setAttribute("aria-expanded", "true");
    panel.querySelector<HTMLElement>('[aria-selected="true"]')?.focus({ preventScroll: true });
  };
  for (const option of select.options) {
    // A disabled option only names the current state, such as mixed values, and is not offered as a choice.
    if (option.disabled) continue;
    const button = doc.createElement("button");
    button.type = "button";
    button.setAttribute("role", "option");
    button.setAttribute("aria-label", option.textContent!);
    button.dataset.value = option.value;
    const text = doc.createElement("span");
    text.textContent = option.textContent;
    button.append(preview(option.value), text);
    button.onclick = () => {
      select.value = option.value;
      close();
      trigger.focus({ preventScroll: true });
      update();
      select.dispatchEvent(new doc.defaultView!.Event("change", { bubbles: true }));
    };
    panel.append(button);
  }
  trigger.onclick = open;
  trigger.onkeydown = (event) => {
    if (["ArrowDown", "ArrowUp"].includes(event.key)) {
      event.preventDefault();
      event.stopPropagation();
      open();
    }
  };
  panel.onkeydown = (event) => {
    event.stopPropagation();
    if (event.key === "Escape" || event.key === "Tab") {
      close();
      trigger.focus({ preventScroll: true });
      if (event.key === "Escape") event.preventDefault();
      return;
    }
    const keys = ["ArrowDown", "ArrowUp", "Home", "End"];
    if (!keys.includes(event.key)) return;
    event.preventDefault();
    const options = [...panel.querySelectorAll<HTMLButtonElement>("button")],
      index = options.indexOf(doc.activeElement as HTMLButtonElement);
    options[
      event.key === "Home"
        ? 0
        : event.key === "End"
          ? options.length - 1
          : (index + (event.key === "ArrowDown" ? 1 : -1) + options.length) % options.length
    ]!.focus({ preventScroll: true });
  };
  panel.addEventListener("toggle", () => trigger.setAttribute("aria-expanded", String(panel.matches(":popover-open"))));
  select.addEventListener("change", update);
  wrap.append(trigger, panel);
  update();
}
