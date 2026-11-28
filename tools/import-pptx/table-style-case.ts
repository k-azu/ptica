import { strFromU8, strToU8, unzipSync, type Zippable, zipSync } from "fflate";
import { generate } from "./generate.ts";

export const TABLE_STYLE_ID = "{0D747A86-8D23-4410-AC24-100000000001}";
const fill = (value: string) => `<a:fill><a:solidFill><a:srgbClr val="${value}"/></a:solidFill></a:fill>`;
const borders = ["left", "right", "top", "bottom", "insideH", "insideV"]
  .map((side) => `<a:${side}><a:ln w="12700"><a:solidFill><a:srgbClr val="445566"/></a:solidFill></a:ln></a:${side}>`)
  .join("");
export const TABLE_STYLE_XML = `<a:tblStyle styleId="${TABLE_STYLE_ID}" styleName="評価用の行スタイル"><a:wholeTbl><a:tcTxStyle><a:fontRef idx="minor"><a:srgbClr val="000000"/></a:fontRef><a:schemeClr val="dk1"/></a:tcTxStyle><a:tcStyle><a:tcBdr>${borders}</a:tcBdr>${fill("FFFFFF")}</a:tcStyle></a:wholeTbl><a:band1H><a:tcStyle>${fill("E8EEF4")}</a:tcStyle></a:band1H><a:band2H><a:tcStyle/></a:band2H><a:lastRow><a:tcTxStyle i="on"/><a:tcStyle>${fill("DDEEFF")}</a:tcStyle></a:lastRow><a:firstRow><a:tcTxStyle b="on"><a:schemeClr val="lt1"/></a:tcTxStyle><a:tcStyle><a:fill><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:fill></a:tcStyle></a:firstRow></a:tblStyle>`;

export function tableStyleCase(slides: number): Uint8Array {
  const parts = unzipSync(generate({ slides, media: "shared", table: true }));
  parts["ppt/tableStyles.xml"] = strToU8(
    `<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="${TABLE_STYLE_ID}">${TABLE_STYLE_XML}</a:tblStyleLst>`,
  );
  for (let i = 1; i <= slides; i++) {
    const path = `ppt/slides/slide${i}.xml`;
    parts[path] = strToU8(
      strFromU8(parts[path]!).replace(
        "<a:tblPr/>",
        `<a:tblPr firstRow="1" lastRow="1" bandRow="1"><a:tableStyleId>${TABLE_STYLE_ID}</a:tableStyleId></a:tblPr>`,
      ),
    );
  }
  const files: Zippable = {};
  for (const [path, data] of Object.entries(parts)) files[path] = [data, { mtime: new Date("1980-01-01T00:00:00Z") }];
  return zipSync(files, { level: 6 });
}
