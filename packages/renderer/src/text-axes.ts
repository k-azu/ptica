/** DOMの矩形を行の進行方向がx、次の行への方向がyになる座標へ写す。 */
export function textAxes(paragraph: HTMLElement) {
  const mode = paragraph.style.writingMode;
  const vertical = !!mode && mode !== "horizontal-tb";
  const reversed = mode === "sideways-lr";
  const rtl = mode === "vertical-rl" || mode === "sideways-rl";
  return {
    vertical,
    reversed,
    dimension: vertical ? ("height" as const) : ("width" as const),
    rect: (rect: Pick<DOMRect, "left" | "right" | "top" | "bottom" | "width" | "height">) =>
      !vertical
        ? rect
        : {
            left: reversed ? -rect.bottom : rect.top,
            right: reversed ? -rect.top : rect.bottom,
            top: rtl ? -rect.right : rect.left,
            bottom: rtl ? -rect.left : rect.right,
            width: rect.height,
            height: rect.width,
          },
  };
}
