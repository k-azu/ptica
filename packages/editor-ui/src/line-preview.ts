// Pictures of lines for the fields and the lists, from the shapes that the slide draws.
import { type ConnectorKind, type Line, type LineEnd, type PresetGeometry, presetOutline } from "@ptica/core/engine";
import { dashLengths, lineEndShape } from "@ptica/renderer/adapter";

const NS = "http://www.w3.org/2000/svg";
const [WIDTH, HEIGHT] = [64, 24];
const MIDDLE = HEIGHT / 2;
/** The picture is 18 px high, so this many of its units are a CSS px, and this many a point. */
const PX = HEIGHT / 18;
const POINT = (PX * 4) / 3;
const STROKE = 1.5 * PX;
/** The ends of thin lines are as large as those of a line of 2 pt, as on the slide. */
const END_BASE = 2 * POINT;

/** A narrow place shows the side that side names, at the same scale. */
function linePicture(doc: Document, side: "xMin" | "xMid" | "xMax"): { svg: SVGSVGElement; path(d: string): SVGPathElement } {
  const svg = doc.createElementNS(NS, "svg");
  svg.setAttribute("class", "pg-line-picture");
  svg.setAttribute("viewBox", `0 0 ${WIDTH} ${HEIGHT}`);
  svg.setAttribute("preserveAspectRatio", `${side}YMid slice`);
  svg.setAttribute("aria-hidden", "true");
  return {
    svg,
    path(d) {
      const path = doc.createElementNS(NS, "path");
      path.setAttribute("d", d);
      svg.append(path);
      return path;
    },
  };
}
function stroke(path: SVGPathElement, width: number): void {
  path.setAttribute("fill", "none");
  path.setAttribute("stroke", "currentColor");
  path.setAttribute("stroke-width", String(width));
}

function straightLine(doc: Document, width: number, dash: Extract<Line, { kind: "solid" }>["dash"]): SVGSVGElement {
  const { svg, path } = linePicture(doc, "xMid");
  const line = path(`M0 ${MIDDLE}H${WIDTH}`);
  stroke(line, width);
  const lengths = dashLengths(dash, width);
  if (lengths.length) line.setAttribute("stroke-dasharray", lengths.join(" "));
  return svg;
}
export const dashPreview = (doc: Document, dash: Extract<Line, { kind: "solid" }>["dash"]): SVGSVGElement =>
  straightLine(doc, STROKE, dash);
/** A picture of a line of a width in points. */
export const widthPreview = (doc: Document, width: number): SVGSVGElement => straightLine(doc, Math.max(width * POINT, PX / 2), "solid");

/** A picture of an end of a line, on the side where the end is. */
export function endPreview(doc: Document, end: LineEnd, side: "headEnd" | "tailEnd"): SVGSVGElement {
  const { svg, path } = linePicture(doc, side === "headEnd" ? "xMin" : "xMax");
  const shape = lineEndShape(end, STROKE, END_BASE);
  // The part of the shape past the end of the line stays in the picture.
  const at = WIDTH - 1 - (shape ? shape.length * (1 - shape.tip / 10) : 0);
  const mirror = side === "headEnd" ? `translate(${WIDTH} 0) scale(-1 1) ` : "";
  const line = path(`M0 ${MIDDLE}H${at - (shape?.cut ?? 0)}`);
  stroke(line, STROKE);
  if (mirror) line.setAttribute("transform", mirror.trim());
  if (shape) {
    const drawn = path(shape.d);
    drawn.setAttribute("fill", "currentColor");
    const scale = `scale(${shape.length / 10} ${shape.height / 10})`;
    drawn.setAttribute("transform", `${mirror}translate(${at} ${MIDDLE}) ${scale} translate(${-shape.tip} -5)`);
  }
  return svg;
}

const CONNECTORS: Record<ConnectorKind, PresetGeometry> = {
  straight: "straightConnector1",
  elbow: "bentConnector3",
  curved: "curvedConnector3",
};
/** A picture of a line of a kind. */
export function connectorPreview(doc: Document, kind: ConnectorKind): SVGSVGElement {
  const { svg, path } = linePicture(doc, "xMid");
  const [width, height] = [22, 16];
  for (const { d } of presetOutline(CONNECTORS[kind], width, height).paths) {
    const line = path(d);
    line.setAttribute("transform", `translate(${(WIDTH - width) / 2} ${(HEIGHT - height) / 2})`);
    stroke(line, STROKE);
  }
  return svg;
}
