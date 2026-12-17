// スライド以外の固定的なパーツ（テーマ、マスター、レイアウト、プロパティ）。
import type { Deck, Theme } from "@ptica/core/app-api";
import { PAGE_NUMBER_EXT, PAGE_NUMBER_NS } from "./page-numbering.ts";
import { sectionsXml } from "./sections.ts";
import { attrs, escapeText, NS, PML_NS, XML_DECL } from "./xml.ts";

export const MASTER_ID = 2147483648;
export const FIRST_SLIDE_ID = 256;

/** Required group properties at the beginning of spTree use the parent coordinate system. */
export const SP_TREE_ROOT =
  '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
  '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>';

const CLR_MAP =
  '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" ' +
  'accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>';

const THEME_COLOR_ORDER = [
  "dk1",
  "lt1",
  "dk2",
  "lt2",
  "accent1",
  "accent2",
  "accent3",
  "accent4",
  "accent5",
  "accent6",
  "hlink",
  "folHlink",
] as const;

export function themeXml(theme: Theme): string {
  const colors = THEME_COLOR_ORDER.map((k) => `<a:${k}><a:srgbClr val="${theme.colors[k]}"/></a:${k}>`).join("");
  const font = (tag: string, f: Theme["fonts"]["major"]) =>
    `<a:${tag}><a:latin${attrs({ typeface: f.latin })}/><a:ea typeface=""/><a:cs typeface=""/>` +
    `<a:font${attrs({ script: "Jpan", typeface: f.eastAsian })}/></a:${tag}>`;
  const solid = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';
  const x3 = (s: string) => s + s + s;
  return (
    `${XML_DECL}<a:theme xmlns:a="${NS.a}"${attrs({ name: theme.name })}>` +
    "<a:themeElements>" +
    `<a:clrScheme${attrs({ name: theme.name })}>${colors}</a:clrScheme>` +
    `<a:fontScheme${attrs({ name: theme.name })}>${font("majorFont", theme.fonts.major)}${font("minorFont", theme.fonts.minor)}</a:fontScheme>` +
    '<a:fmtScheme name="Ptica">' +
    `<a:fillStyleLst>${x3(solid)}</a:fillStyleLst>` +
    `<a:lnStyleLst>${x3(`<a:ln w="12700">${solid}</a:ln>`)}</a:lnStyleLst>` +
    `<a:effectStyleLst>${x3("<a:effectStyle><a:effectLst/></a:effectStyle>")}</a:effectStyleLst>` +
    `<a:bgFillStyleLst>${x3(solid)}</a:bgFillStyleLst>` +
    "</a:fmtScheme>" +
    "</a:themeElements>" +
    "<a:objectDefaults/><a:extraClrSchemeLst/>" +
    "</a:theme>"
  );
}

function levelStyle(sz: number, font: "mj" | "mn"): string {
  return (
    `<a:lvl1pPr><a:defRPr sz="${sz}" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill>` +
    `<a:latin typeface="+${font}-lt"/><a:ea typeface="+${font}-ea"/><a:cs typeface="+${font}-cs"/></a:defRPr></a:lvl1pPr>`
  );
}

/** layoutCount 個のレイアウトを rId1… で参照する。placeholders はマスターのプレースホルダーの図形。 */
export function slideMasterXml(layoutCount = 1, placeholders = "", firstLayoutId = MASTER_ID + 1): string {
  const layouts = Array.from({ length: layoutCount }, (_, i) => `<p:sldLayoutId id="${firstLayoutId + i}" r:id="rId${i + 1}"/>`).join("");
  return (
    `${XML_DECL}<p:sldMaster ${PML_NS}>` +
    `<p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree>${SP_TREE_ROOT}${placeholders}</p:spTree></p:cSld>` +
    CLR_MAP +
    `<p:sldLayoutIdLst>${layouts}</p:sldLayoutIdLst>` +
    "<p:txStyles>" +
    `<p:titleStyle>${levelStyle(4400, "mj")}</p:titleStyle>` +
    `<p:bodyStyle>${levelStyle(2800, "mn")}</p:bodyStyle>` +
    `<p:otherStyle>${levelStyle(1800, "mn")}</p:otherStyle>` +
    "</p:txStyles>" +
    "</p:sldMaster>"
  );
}

export function presentationXml(
  slideRelIds: string[],
  size: { cx: number; cy: number },
  notesMasterRelId?: string,
  numbering?: Deck["pageNumbering"],
  masterRelIds = ["rId1"],
  sections?: Deck["sections"],
  slideIds: string[] = [],
  strictFirstAndLastChars?: boolean,
): string {
  const slides = slideRelIds.length
    ? `<p:sldIdLst>${slideRelIds.map((rid, i) => `<p:sldId id="${FIRST_SLIDE_ID + i}" r:id="${rid}"/>`).join("")}</p:sldIdLst>`
    : "";
  const extensions =
    (numbering
      ? `<p:ext uri="${PAGE_NUMBER_EXT}"><cx:pageNumbering xmlns:cx="${PAGE_NUMBER_NS}" enabled="${numbering.enabled ? 1 : 0}"/></p:ext>`
      : "") + sectionsXml(sections, slideIds);
  return (
    `${XML_DECL}<p:presentation ${PML_NS} saveSubsetFonts="1"${attrs({ firstSlideNum: numbering?.start, strictFirstAndLastChars })}>` +
    `<p:sldMasterIdLst>${masterRelIds.map((rid, i) => `<p:sldMasterId id="${MASTER_ID + i}" r:id="${rid}"/>`).join("")}</p:sldMasterIdLst>` +
    (notesMasterRelId ? `<p:notesMasterIdLst><p:notesMasterId r:id="${notesMasterRelId}"/></p:notesMasterIdLst>` : "") +
    slides +
    `<p:sldSz${attrs({ cx: size.cx, cy: size.cy })}/>` +
    '<p:notesSz cx="6858000" cy="9144000"/>' +
    (extensions ? `<p:extLst>${extensions}</p:extLst>` : "") +
    "</p:presentation>"
  );
}

export const presPropsXml = () => `${XML_DECL}<p:presentationPr ${PML_NS}/>`;
export const viewPropsXml = () => `${XML_DECL}<p:viewPr ${PML_NS}/>`;
export const tableStylesXml = () => `${XML_DECL}<a:tblStyleLst xmlns:a="${NS.a}" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>`;

export interface DocumentProperties {
  title?: string;
  /** 指定しない場合は日時を書き込まない（同じ入力から同じ出力を得るため）。 */
  created?: Date;
}

/** Strip XML 1.0 illegal control characters and lone surrogates from host-provided metadata strings. */
function sanitizeXml10(text: string): string {
  let out = "";
  for (let i = 0; i < text.length; i++) {
    const code = text.charCodeAt(i);
    if (code >= 0xd800 && code <= 0xdbff) {
      const next = text.charCodeAt(i + 1);
      if (next >= 0xdc00 && next <= 0xdfff) {
        out += text[i]! + text[i + 1]!;
        i++;
      }
      continue;
    }
    if (code >= 0xdc00 && code <= 0xdfff) continue;
    if (code === 0x09 || code === 0x0a || code === 0x0d || (code >= 0x20 && code !== 0xfffe && code !== 0xffff)) out += text[i]!;
  }
  return out;
}

export function corePropsXml(props: DocumentProperties): string {
  if (props.created !== undefined && Number.isNaN(props.created.getTime())) throw new Error("Invalid created date in document properties.");
  const date = props.created
    ? `<dcterms:created xsi:type="dcterms:W3CDTF">${props.created.toISOString().replace(/\.\d{3}Z$/, "Z")}</dcterms:created>`
    : "";
  return (
    `${XML_DECL}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ` +
    'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" ' +
    'xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
    (props.title !== undefined ? `<dc:title>${escapeText(sanitizeXml10(props.title))}</dc:title>` : "") +
    date +
    "</cp:coreProperties>"
  );
}

export function appPropsXml(slideCount: number): string {
  return (
    `${XML_DECL}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" ` +
    'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">' +
    `<Application>Ptica</Application><Slides>${slideCount}</Slides>` +
    "</Properties>"
  );
}

export function notesSlideXml(notes: string, lang: string): string {
  const paragraphs = notes
    .split(/\r\n|\r|\n/)
    .map(
      (line) =>
        `<a:p><a:r><a:rPr${attrs({ lang })} sz="1200"/><a:t xml:space="preserve">${escapeText(line)}</a:t></a:r><a:endParaRPr${attrs({ lang })} sz="1200"/></a:p>`,
    )
    .join("");
  const body = `<p:sp><p:nvSpPr><p:cNvPr id="2" name="発表者ノート"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="685800" y="4114800"/><a:ext cx="5486400" cy="4114800"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>${paragraphs}</p:txBody></p:sp>`;
  return `${XML_DECL}<p:notes ${PML_NS}><p:cSld><p:spTree>${SP_TREE_ROOT}${body}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>`;
}
export function notesMasterXml(): string {
  return `${XML_DECL}<p:notesMaster ${PML_NS}><p:cSld><p:spTree>${SP_TREE_ROOT}</p:spTree></p:cSld>${CLR_MAP}<p:notesStyle/></p:notesMaster>`;
}
