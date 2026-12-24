const steps = [
  ["sm", "小", 2 / 3],
  ["med", "中", 1],
  ["lg", "大", 5 / 3],
] as const;
export const lineEndSizes = steps.flatMap(([width, w, scaleY]) =>
  steps.map(([length, l, scaleX]) => ({ value: `${width}-${length}`, label: `幅${w}・長さ${l}`, width, length, scaleX, scaleY })),
);

const NS = "http://www.w3.org/2000/svg";

/** A picture of a dash or of an end of a line, on the side that the end is on. */
export function linePreview(doc: Document, value: string, kind: "dash" | "headEnd" | "tailEnd", scaleX = 1, scaleY = 1): SVGSVGElement {
  const svg = doc.createElementNS(NS, "svg");
  svg.setAttribute("class", "pg-line-picture");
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

/** A picture of a line of a width in points. */
export function widthPreview(doc: Document, width: number): SVGSVGElement {
  const svg = linePreview(doc, "solid", "dash");
  svg.querySelector("path")!.setAttribute("stroke-width", String(Math.min(width, 12)));
  return svg;
}

/** A picture of the way that a connector takes. */
export function routingPreview(doc: Document, routing: string): SVGSVGElement {
  const svg = linePreview(doc, "solid", "dash");
  svg.querySelector("path")!.setAttribute("d", routing === "straight" ? "M5 17L59 3" : "M5 17H32V3H59");
  return svg;
}
