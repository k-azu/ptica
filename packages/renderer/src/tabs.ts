import { textAxes } from "./text-axes.ts";

/** タブがある段落だけを等倍の非表示DOMで測る。選択中の本体DOMは移動しない。 */
export function alignTabs(paragraph: HTMLElement, width: number): void {
  const originals = [...paragraph.querySelectorAll<HTMLElement>("[data-tab]")];
  const doc = paragraph.ownerDocument;
  if (!originals.length || !doc.body || !Number.isFinite(width) || width <= 0) return;
  const axes = textAxes(paragraph),
    rect = axes.rect;
  const config = JSON.parse(paragraph.dataset.tabs ?? "{}") as { step?: number; stops?: { position: number; align: string }[] };
  const step = config.step ?? 48;
  const stops = [...(config.stops ?? [])];
  // ぶら下げ行の最初のタブは本文の左端へ進む。既定の半インチ先へ飛ばさない。
  const indent = parseFloat(axes.vertical ? paragraph.style.paddingInlineStart : paragraph.style.paddingLeft);
  if (indent > 0 && parseFloat(paragraph.style.textIndent) < 0 && !stops.some((s) => s.position === indent))
    stops.push({ position: indent, align: "left" });
  stops.sort((a, b) => a.position - b.position);
  const host = doc.createElement("div");
  Object.assign(host.style, {
    position: "fixed",
    visibility: "hidden",
    pointerEvents: "none",
    left: "0",
    top: "0",
    [axes.dimension]: `${width}px`,
  });
  const clone = paragraph.cloneNode(true) as HTMLElement;
  clone.removeAttribute("contenteditable");
  clone.style.textAlign = "left";
  host.append(clone);
  doc.body.append(host);
  try {
    if (!rect(clone.getBoundingClientRect()).height) return;
    const tabs = [...clone.querySelectorAll<HTMLElement>("[data-tab]")];
    const boundaries = [...clone.querySelectorAll<HTMLElement>("[data-tab], br, [data-end]")];
    for (const [index, tab] of tabs.entries()) {
      tab.style[axes.dimension] = "0px";
      const x = rect(tab.getBoundingClientRect()).left - rect(clone.getBoundingClientRect()).left;
      const stop = stops.find((s) => s.position > x + 0.01) ?? { position: (Math.floor(x / step) + 1) * step, align: "left" };
      let offset = 0;
      const end = boundaries[boundaries.indexOf(tab) + 1];
      if (end && stop.align !== "left") {
        const range = doc.createRange();
        range.setStartAfter(tab);
        range.setEndBefore(end);
        const content = rect(range.getBoundingClientRect());
        offset = content.width * (stop.align === "center" ? 0.5 : 1);
        if (stop.align === "decimal") {
          const walker = doc.createTreeWalker(clone, 4);
          for (let node = walker.nextNode(); node; node = walker.nextNode()) {
            if (!range.intersectsNode(node) || node.parentElement?.closest("[data-tab], [data-hang], .cx-bullet, [data-end]")) continue;
            const pos = node.textContent?.search(/[.．]/) ?? -1;
            if (pos >= 0) {
              const dot = doc.createRange();
              dot.setStart(node, pos);
              dot.setEnd(node, pos + 1);
              offset = rect(dot.getBoundingClientRect()).left - content.left;
              break;
            }
          }
        }
      }
      const size = Math.max(0, stop.position - x - offset);
      tab.style[axes.dimension] = `${size}px`;
      originals[index]!.style[axes.dimension] = tab.style[axes.dimension];
    }
  } finally {
    host.remove();
  }
}
