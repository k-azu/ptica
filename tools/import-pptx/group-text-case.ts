import { strToU8, type Zippable, zipSync } from "fflate";
import { createEmptyDeck, createSlide } from "../../packages/extension-office/src/model.ts";
import { exportPptxParts } from "../../packages/extension-office/src/pptx.ts";

const xfrm = (cx: number, cy: number) =>
  `<a:xfrm><a:off x="1000000" y="1000000"/><a:ext cx="${cx}" cy="${cy}"/><a:chOff x="0" y="0"/><a:chExt cx="4000000" cy="2000000"/></a:xfrm>`;
const group = (id: number, transform: string, children: string) =>
  `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="拡縮${id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>${transform}</p:grpSpPr>${children}</p:grpSp>`;
const line =
  '<a:ln w="25400"><a:solidFill><a:srgbClr val="156082"/></a:solidFill><a:prstDash val="dash"/><a:headEnd type="triangle" w="lg" len="sm"/></a:ln>';
const font = '<a:latin typeface="Meiryo"/><a:ea typeface="Meiryo"/>';
const frame = (y: number, cy: number) => `<a:xfrm><a:off x="200000" y="${y}"/><a:ext cx="3600000" cy="${cy}"/></a:xfrm>`;

/** 座標倍率と文字・線の保存値を独立に指定し、二重拡縮を検出する資料。 */
export function groupTextCase(slideCount = 6): Uint8Array {
  const deck = createEmptyDeck();
  for (let i = 0; i < slideCount; i++) deck.slides.push(createSlide(`s${i}`));
  const parts = exportPptxParts(deck).data;
  for (let i = 0; i < slideCount; i++) {
    const variant = i % 6;
    const [cx, cy] =
      variant === 1
        ? [2000000, 1000000]
        : variant === 2 || variant === 4
          ? [8000000, 4000000]
          : variant === 3
            ? [8000000, 2000000]
            : [4000000, 2000000];
    const autofit = variant === 5 ? '<a:normAutofit fontScale="75000"/>' : "<a:noAutofit/>";
    const body = `<p:txBody><a:bodyPr lIns="91440" rIns="91440" tIns="45720" bIns="45720">${autofit}</a:bodyPr><a:lstStyle/><a:p><a:pPr marL="91440" indent="-45720"><a:lnSpc><a:spcPct val="120000"/></a:lnSpc><a:spcBef><a:spcPts val="200"/></a:spcBef><a:spcAft><a:spcPts val="300"/></a:spcAft><a:buSzPct val="80000"/><a:buChar char="•"/><a:defRPr sz="2400" spc="120">${font}</a:defRPr></a:pPr><a:r><a:t>文字と線 ${i + 1}</a:t></a:r><a:br/><a:r><a:rPr sz="1800"/> <a:t>明示改行</a:t></a:r><a:endParaRPr sz="2000"/></a:p><a:p><a:pPr><a:lnSpc><a:spcPts val="2200"/></a:lnSpc><a:buNone/><a:defRPr sz="1600">${font}</a:defRPr></a:pPr><a:r><a:t>固定行間</a:t></a:r></a:p></p:txBody>`;
    const shape = `<p:sp><p:nvSpPr><p:cNvPr id="4" name="文字と枠線"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>${frame(100000, 1500000)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/>${line}</p:spPr>${body}</p:sp>`;
    const connector = `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="5" name="矢印"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr>${frame(1800000, 0)}<a:prstGeom prst="line"><a:avLst/></a:prstGeom>${line}</p:spPr></p:cxnSp>`;
    const children =
      variant === 4
        ? group(
            3,
            '<a:xfrm><a:off x="0" y="0"/><a:ext cx="2000000" cy="1000000"/><a:chOff x="0" y="0"/><a:chExt cx="4000000" cy="2000000"/></a:xfrm>',
            shape + connector,
          )
        : shape + connector;
    const path = `ppt/slides/slide${i + 1}.xml`;
    parts.set(path, (parts.get(path) as string).replace("</p:spTree>", `${group(2, xfrm(cx!, cy!), children)}</p:spTree>`));
  }
  const files: Zippable = {};
  for (const [name, data] of parts)
    files[name] = [typeof data === "string" ? strToU8(data) : data, { mtime: new Date("1980-01-01T00:00:00Z") }];
  return zipSync(files, { level: 6 });
}
