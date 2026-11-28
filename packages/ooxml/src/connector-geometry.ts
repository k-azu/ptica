import type { ShapeElement } from "@ptica/core/engine";

/** 経路と編集ハンドルで調整ガイドを共有し、拡縮しても直交とハンドル位置を保つ。 */
export function connectorGeometryXml(shape: ShapeElement): string {
  const path = shape.connectorPath!;
  const adjustments = [
    ...(shape.routing === "auto" ? ['<a:gd name="routeAuto" fmla="val 1"/>'] : []),
    `<a:gd name="routeAxis" fmla="val ${path.axis === "x" ? 0 : 1}"/>`,
    `<a:gd name="routeWidth" fmla="val ${path.width}"/>`,
    `<a:gd name="routeHeight" fmla="val ${path.height}"/>`,
  ];
  const guides: string[] = [],
    handles: string[] = [];
  const refs = path.points.map((p, i) => {
    for (const axis of ["x", "y"] as const)
      guides.push(
        `<a:gd name="p${i}${axis}" fmla="*/ ${p[axis]} ${axis === "x" ? "w" : "h"} ${axis === "x" ? "routeWidth" : "routeHeight"}"/>`,
      );
    return { x: `p${i}x`, y: `p${i}y` };
  });
  for (let i = 0; i < path.points.length - 3; i++) {
    const axis = i % 2 === 0 ? path.axis : path.axis === "x" ? "y" : "x",
      name = `bend${i}`,
      position = `bendPos${i}`;
    adjustments.push(`<a:gd name="${name}" fmla="val ${path.points[i + 1]![axis]}"/>`);
    guides.push(`<a:gd name="${position}" fmla="*/ ${name} ${axis === "x" ? "w" : "h"} ${axis === "x" ? "routeWidth" : "routeHeight"}"/>`);
    refs[i + 1]![axis] = position;
    refs[i + 2]![axis] = position;
  }
  for (let i = 0; i < path.points.length - 3; i++) {
    const axis = i % 2 === 0 ? path.axis : path.axis === "x" ? "y" : "x",
      other = axis === "x" ? "y" : "x",
      cap = axis.toUpperCase();
    guides.push(`<a:gd name="mid${i}" fmla="+/ ${refs[i + 1]![other]} ${refs[i + 2]![other]} 2"/>`);
    handles.push(
      `<a:ahXY gdRef${cap}="bend${i}" min${cap}="-2147483647" max${cap}="2147483647"><a:pos x="${axis === "x" ? `bendPos${i}` : `mid${i}`}" y="${axis === "y" ? `bendPos${i}` : `mid${i}`}"/></a:ahXY>`,
    );
  }
  const commands = refs.map((p, i) => `<a:${i ? "lnTo" : "moveTo"}><a:pt x="${p.x}" y="${p.y}"/></a:${i ? "lnTo" : "moveTo"}>`).join("");
  // pathの独立した拡縮は使わず、図形のw/hから求めた座標をそのまま描く。
  return `<a:custGeom><a:avLst>${adjustments.join("")}</a:avLst><a:gdLst>${guides.join("")}</a:gdLst><a:ahLst>${handles.join("")}</a:ahLst><a:cxnLst/><a:rect l="0" t="0" r="w" b="h"/><a:pathLst><a:path fill="none" stroke="1" extrusionOk="0">${commands}</a:path></a:pathLst></a:custGeom>`;
}
