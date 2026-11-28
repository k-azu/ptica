import { strToU8, type Zippable, zipSync } from "fflate";
import { createEmptyDeck, createSlide } from "../../packages/extension-office/src/model.ts";
import { exportPptxParts } from "../../packages/extension-office/src/pptx.ts";

const shape = (id: number, props: string, text = "") =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="図形${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${props}<a:ln><a:noFill/></a:ln></p:spPr>${text ? `<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="ja-JP" sz="2400"/><a:t>${text}</a:t></a:r></a:p></p:txBody>` : ""}</p:sp>`;
const frame = (x: number, y: number, cx: number, cy: number) =>
  `<a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>`;
const group = (id: number, props: string, children: string) =>
  `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="グループ${id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>${props}</p:grpSpPr>${children}</p:grpSp>`;
const solid = (transforms: string) => `<a:solidFill><a:srgbClr val="FF0000">${transforms}</a:srgbClr></a:solidFill>`;

/** 変換前の座標系と色変換を明示する。PowerPointの描画結果とは区別する。 */
export function layoutCase(slideCount = 2): Uint8Array {
  const deck = createEmptyDeck();
  for (let i = 0; i < slideCount; i++) deck.slides.push(createSlide(`s${i}`));
  const parts = exportPptxParts(deck).data;
  const nested = group(
    2,
    '<a:xfrm rot="5400000" flipH="1"><a:off x="1000000" y="1000000"/><a:ext cx="4000000" cy="2000000"/><a:chOff x="100" y="200"/><a:chExt cx="400" cy="200"/></a:xfrm>' +
      solid('<a:lumMod val="50000"/><a:lumOff val="50000"/>'),
    group(
      3,
      '<a:xfrm rot="10800000" flipV="1"><a:off x="150" y="220"/><a:ext cx="100" cy="60"/><a:chOff x="10" y="20"/><a:chExt cx="50" cy="30"/></a:xfrm><a:grpFill/>',
      shape(4, `${frame(20, 25, 10, 5)}<a:grpFill/>`),
    ),
  );
  const transforms = [
    '<a:lumMod val="50000"/>',
    '<a:lumMod val="50000"/><a:lumOff val="50000"/>',
    '<a:satMod val="0"/>',
    '<a:satOff val="-50000"/>',
    '<a:alpha val="60000"/><a:alphaMod val="50000"/><a:alphaOff val="10000"/>',
    '<a:tint val="50000"/><a:shade val="50000"/>',
  ];
  for (let i = 0; i < slideCount; i++) {
    const path = `ppt/slides/slide${i + 1}.xml`;
    const patches = transforms
      .map((t, j) => shape(5 + j, frame(5500000 + (j % 3) * 1500000, 1500000 + Math.floor(j / 3) * 1500000, 1000000, 1000000) + solid(t)))
      .join("");
    const label = shape(11, `${frame(500000, 300000, 10000000, 500000)}<a:noFill/>`, `グループと色 ${i + 1}`);
    parts.set(path, (parts.get(path) as string).replace("</p:spTree>", `${nested + patches + label}</p:spTree>`));
  }
  const files: Zippable = {};
  for (const [name, data] of parts)
    files[name] = [typeof data === "string" ? strToU8(data) : data, { mtime: new Date("1980-01-01T00:00:00Z") }];
  return zipSync(files, { level: 6 });
}
