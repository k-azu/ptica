import { strToU8, type Zippable, zipSync } from "fflate";
import { createEmptyDeck, createSlide } from "../../packages/extension-office/src/model.ts";
import { exportPptxParts } from "../../packages/extension-office/src/pptx.ts";

const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const P = "http://schemas.openxmlformats.org/presentationml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const namespaces = `xmlns:a="${A}" xmlns:p="${P}" xmlns:r="${R}"`;
const group = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>';
const colorMap =
  'bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"';
const relationship = (id: string, type: string, target: string) => `<Relationship Id="${id}" Type="${R}/${type}" Target="${target}"/>`;
const relationships = (entries: string) =>
  `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${entries}</Relationships>`;

function shape(id: number, name: string, ph: string, props: string, body: string) {
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr>${ph ? `<p:ph ${ph}/>` : ""}</p:nvPr></p:nvSpPr><p:spPr>${props}</p:spPr>${body ? `<p:txBody>${body}</p:txBody>` : ""}</p:sp>`;
}
const run = (text: string, style = "") => `<a:r><a:rPr lang="ja-JP" ${style}/><a:t>${text}</a:t></a:r>`;
const paragraph = (text: string, props = "", style = "") => `<a:p>${props ? `<a:pPr ${props}/>` : ""}${run(text, style)}</a:p>`;
const body = (paragraphs: string, attrs = "", list = "") => `<a:bodyPr ${attrs}/><a:lstStyle>${list}</a:lstStyle>${paragraphs}`;

/** 仕様から組み立てた合成資料。PowerPointが作成・描画した原本とは区別する。 */
export function inheritanceCase(slideCount = 4, completeTransforms = false): Uint8Array {
  const deck = createEmptyDeck();
  for (let i = 0; i < slideCount; i++) deck.slides.push(createSlide(`s${i}`));
  const parts = exportPptxParts(deck).data;
  const baseTheme = parts.get("ppt/theme/theme1.xml") as string;
  for (const variant of [1, 2]) {
    const font = variant === 1 ? "Yu Gothic" : "Meiryo";
    const accent = variant === 1 ? "156082" : "C0504D";
    parts.set(
      `ppt/theme/theme${variant}.xml`,
      baseTheme
        .replace(/<a:accent1>.*?<\/a:accent1>/, `<a:accent1><a:srgbClr val="${accent}"/></a:accent1>`)
        .replace(/<a:ea typeface="[^"]*"\/>/g, '<a:ea typeface=""/>')
        .replace(/<a:font script="Jpan" typeface="[^"]*"\/>/g, "")
        .replace(/<\/a:majorFont>/, `<a:font script="Jpan" typeface="${font}"/></a:majorFont>`)
        .replace(/<\/a:minorFont>/, `<a:font script="Jpan" typeface="${font}"/></a:minorFont>`),
    );
    const masterShapes =
      shape(
        2,
        "タイトルの例文",
        'type="title" idx="0"',
        '<a:xfrm><a:off x="457200" y="274320"/><a:ext cx="10972800" cy="914400"/></a:xfrm>',
        body(paragraph("取り込まないタイトル")),
      ) +
      shape(
        3,
        "本文の例文",
        'type="body" idx="1"',
        `<a:xfrm><a:off x="457200" y="1828800"/><a:ext cx="10972800" cy="2743200"/></a:xfrm><a:ln w="19050"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill><a:headEnd type="triangle" w="lg" len="lg"/></a:ln>`,
        body(paragraph("取り込まない本文"), 'lIns="182880" tIns="91440"', '<a:lvl1pPr><a:defRPr i="1"/></a:lvl1pPr>'),
      ) +
      shape(
        4,
        "フッターの例文",
        'type="ftr" idx="2"',
        '<a:xfrm><a:off x="457200" y="5943600"/><a:ext cx="10972800" cy="457200"/></a:xfrm>',
        body(paragraph("取り込まないフッター"), "", '<a:lvl1pPr><a:defRPr sz="1200"/></a:lvl1pPr>'),
      );
    const defaultRun = (size: number) =>
      `<a:defRPr sz="${size}"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/></a:defRPr>`;
    parts.set(
      `ppt/slideMasters/slideMaster${variant}.xml`,
      `<p:sldMaster ${namespaces}><p:cSld><p:spTree>${group}${masterShapes}</p:spTree></p:cSld><p:clrMap ${colorMap}/><p:sldLayoutIdLst><p:sldLayoutId id="${2147483648 + variant}" r:id="rLayout"/></p:sldLayoutIdLst><p:txStyles><p:titleStyle><a:lvl1pPr>${defaultRun(3600)}</a:lvl1pPr></p:titleStyle><p:bodyStyle><a:lvl1pPr marL="0">${defaultRun(2400)}</a:lvl1pPr><a:lvl2pPr marL="365760">${defaultRun(2000)}</a:lvl2pPr></p:bodyStyle><p:otherStyle><a:lvl1pPr>${defaultRun(1200)}</a:lvl1pPr></p:otherStyle></p:txStyles></p:sldMaster>`,
    );
    parts.set(
      `ppt/slideMasters/_rels/slideMaster${variant}.xml.rels`,
      relationships(
        relationship("rLayout", "slideLayout", `../slideLayouts/slideLayout${variant}.xml`) +
          relationship("rTheme", "theme", `../theme/theme${variant}.xml`),
      ),
    );
    const layoutShapes =
      shape(2, "タイトル", 'type="title" idx="0"', "", body(paragraph("取り込まないタイトル"))) +
      shape(
        3,
        "本文",
        'type="body" idx="7"',
        `<a:xfrm><a:off x="${variant === 1 ? 914400 : 1371600}" y="1828800"/></a:xfrm><a:ln><a:headEnd type="arrow"/></a:ln>`,
        body(paragraph("取り込まない本文"), "", '<a:lvl1pPr><a:defRPr b="1"/></a:lvl1pPr>'),
      ) +
      shape(
        4,
        "フッター",
        'type="ftr" idx="8"',
        "",
        body(paragraph("取り込まないフッター"), "", '<a:lvl1pPr><a:defRPr sz="1200"/></a:lvl1pPr>'),
      );
    parts.set(
      `ppt/slideLayouts/slideLayout${variant}.xml`,
      `<p:sldLayout ${namespaces} type="obj" preserve="1"><p:cSld><p:spTree>${group}${layoutShapes}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`,
    );
    parts.set(
      `ppt/slideLayouts/_rels/slideLayout${variant}.xml.rels`,
      relationships(relationship("rMaster", "slideMaster", `../slideMasters/slideMaster${variant}.xml`)),
    );
  }
  for (let i = 1; i <= slideCount; i++) {
    const variant = i % 2 === 1 ? 1 : 2;
    const direct = i % 4 === 3;
    const slideShapes =
      shape(2, "タイトル", 'type="title" idx="0"', "", body(paragraph(`継承の確認 ${i}`))) +
      shape(
        3,
        "本文",
        `idx="${i % 4 === 1 ? "007" : "7"}"`,
        direct ? '<a:xfrm><a:off x="1828800" y="2286000"/></a:xfrm><a:ln><a:noFill/></a:ln>' : "",
        body(
          paragraph("日本語とLatin", "", direct ? 'sz="2800" b="0" i="0"' : "") + paragraph("第2レベル", 'lvl="1"'),
          direct ? 'lIns="0"' : "",
        ),
      ) +
      shape(4, "フッター", 'type="ftr" idx="8"', "", body(paragraph("本文とは別の書式")));
    parts.set(
      `ppt/slides/slide${i}.xml`,
      `<p:sld ${namespaces}><p:cSld><p:spTree>${group}${slideShapes}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`,
    );
    parts.set(
      `ppt/slides/_rels/slide${i}.xml.rels`,
      relationships(relationship("rLayout", "slideLayout", `../slideLayouts/slideLayout${variant}.xml`)),
    );
  }
  parts.set(
    "ppt/presentation.xml",
    (parts.get("ppt/presentation.xml") as string).replace(
      /<p:sldMasterIdLst>.*?<\/p:sldMasterIdLst>/,
      '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rIdMaster"/><p:sldMasterId id="2147483649" r:id="rMaster2"/></p:sldMasterIdLst>',
    ),
  );
  // 既存の出力器のマスター参照IDは名前に依存せず使う。
  const presentationRels = parts.get("ppt/_rels/presentation.xml.rels") as string;
  const masterId = presentationRels.match(/<Relationship Id="([^"]+)" Type="[^"]+\/slideMaster"/)![1]!;
  parts.set("ppt/presentation.xml", (parts.get("ppt/presentation.xml") as string).replace('r:id="rIdMaster"', `r:id="${masterId}"`));
  parts.set(
    "ppt/_rels/presentation.xml.rels",
    presentationRels.replace(
      "</Relationships>",
      `${relationship("rMaster2", "slideMaster", "slideMasters/slideMaster2.xml")}</Relationships>`,
    ),
  );
  let types = parts.get("[Content_Types].xml") as string;
  for (const [path, type] of [
    ["slideMasters/slideMaster2", "presentationml.slideMaster"],
    ["slideLayouts/slideLayout2", "presentationml.slideLayout"],
    ["theme/theme2", "theme"],
  ])
    types = types.replace(
      "</Types>",
      `<Override PartName="/ppt/${path}.xml" ContentType="application/vnd.openxmlformats-officedocument.${type}+xml"/></Types>`,
    );
  parts.set("[Content_Types].xml", types);
  if (completeTransforms) {
    // 部分xfrmの修復事例は既定資料に残し、実機再確認用だけ完全な寸法を指定する。
    for (const [name, data] of parts) {
      if (typeof data !== "string" || !/ppt\/(slides|slideLayouts)\//.test(name)) continue;
      parts.set(name, data.replace(/(<a:xfrm><a:off[^>]+\/>)(<\/a:xfrm>)/g, '$1<a:ext cx="10972800" cy="2743200"/>$2'));
    }
  }
  const files: Zippable = {};
  for (const [name, data] of parts)
    files[name] = [typeof data === "string" ? strToU8(data) : data, { mtime: new Date("1980-01-01T00:00:00Z") }];
  return zipSync(files, { level: 6 });
}
