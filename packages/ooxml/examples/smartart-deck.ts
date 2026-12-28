import { shapeTextRect } from "@ptica/core/app-api";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type GroupElement,
} from "@ptica/extension-office/model";
import { bindSmartArt, type SmartArt, smartArtCompositeFrames } from "@ptica/extension-smartart";
import { strToU8 } from "fflate";
import { readSmartArtCompositeLayout, smartArtSourceXml } from "../../extension-smartart/src/read-smartart.ts";
import { ImportDiagnostics } from "../src/import/diagnostics.ts";
import { importLimits } from "../src/import/limits.ts";
import { readXml } from "../src/import/xml.ts";

const DGM = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
const DSP = "http://schemas.microsoft.com/office/drawing/2008/diagram";
const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const LAYOUT = "urn:microsoft.com/office/officeart/2005/8/layout/venn1";
const xml = (source: string) =>
  smartArtSourceXml(
    readXml(strToU8(source), "diagram.xml", { limits: importLimits({}), diagnostics: new ImportDiagnostics(100), nodes: 0 }),
  );

/** 個人情報を含まない最小のネイティブSmartArt。配置制約を持ち、項目を増減できる。 */
export function smartArtDeck({ collapseSingleNode = false } = {}) {
  const deck = createEmptyDeck();
  const shape = (i: number) => `circle${i}`;
  const text = (i: number) => `text${i}`;
  // 検証用の宣言。PowerPoint標準のvenn1の比率とは別の、単純な制約を使う。
  const cases = Array.from({ length: 3 }, (_, n) => {
    const count = n + 1;
    const constraints = Array.from({ length: count }, (_, i) =>
      [shape(i), text(i)]
        .map(
          (target) =>
            `<dgm:constr type="l" for="ch" forName="${target}" refType="w" fact="${i / count}"/><dgm:constr type="t" for="ch" forName="${target}" val="0"/><dgm:constr type="w" for="ch" forName="${target}" refType="w" fact="${1 / count}"/><dgm:constr type="h" for="ch" forName="${target}" refType="h"/>`,
        )
        .join(""),
    ).join("");
    return `<dgm:if axis="ch" ptType="node" func="cnt" op="equ" val="${count}"><dgm:alg type="composite"><dgm:param type="ar" val="1"/></dgm:alg><dgm:constrLst>${constraints}</dgm:constrLst></dgm:if>`;
  }).join("");
  let loops = Array.from(
    { length: 3 },
    (_, i) =>
      `<dgm:forEach axis="ch" ptType="node" st="${i + 1}" cnt="1"><dgm:layoutNode name="${shape(i)}" styleLbl="vennNode1"><dgm:alg type="sp"/><dgm:shape type="ellipse"/></dgm:layoutNode><dgm:layoutNode name="${text(i)}" styleLbl="revTx"><dgm:alg type="tx"/><dgm:shape type="rect" hideGeom="1"/></dgm:layoutNode></dgm:forEach>`,
  ).join("");
  if (collapseSingleNode)
    loops = loops.replace(
      /(<dgm:forEach[^>]*>)([\s\S]*?)(<\/dgm:forEach>)/,
      (_all, start, original, end) =>
        `${start}<dgm:choose><dgm:if axis="root ch" ptType="all node" func="cnt" op="equ" val="1"><dgm:layoutNode name="circle0" styleLbl="vennNode1"><dgm:alg type="tx"/><dgm:shape type="ellipse"/></dgm:layoutNode></dgm:if><dgm:else>${original}</dgm:else></dgm:choose>${end}`,
    );
  const definition = xml(
    `<dgm:layoutDef xmlns:dgm="${DGM}" xmlns:a="${A}" uniqueId="${LAYOUT}"><dgm:layoutNode name="root"><dgm:varLst><dgm:chMax val="3"/></dgm:varLst><dgm:choose>${cases}</dgm:choose><dgm:shape/><dgm:presOf/>${loops}</dgm:layoutNode></dgm:layoutDef>`,
  );
  const model = xml(
    `<dgm:dataModel xmlns:dgm="${DGM}" xmlns:a="${A}" xmlns:dsp="${DSP}"><dgm:ptLst><dgm:pt modelId="0" type="doc"><dgm:prSet loTypeId="${LAYOUT}"/><dgm:spPr/></dgm:pt><dgm:pt modelId="1"><dgm:prSet/><dgm:spPr/></dgm:pt><dgm:pt modelId="100" type="pres"><dgm:prSet presAssocID="0" presName="root"/><dgm:spPr/></dgm:pt></dgm:ptLst><dgm:cxnLst/><dgm:bg/><dgm:whole/><dgm:extLst><a:ext uri="{C0474E55-96D8-42CC-B3EB-9A4D89B98218}"><dsp:dataModelExt relId="drawing"/></a:ext></dgm:extLst></dgm:dataModel>`,
  );
  const art: SmartArt = {
    layoutId: LAYOUT,
    rootModelId: "0",
    nodes: [{ modelId: "1", shapeId: "circle", textId: "text", shapePresentationId: "2", textPresentationId: "3" }],
    layout: readSmartArtCompositeLayout(definition)!,
    source: {
      data: model,
      layout: definition,
      colors: xml(`<dgm:colorsDef xmlns:dgm="${DGM}" uniqueId="urn:ptica:test:colors"/>`),
      style: xml(
        `<dgm:styleDef xmlns:dgm="${DGM}" xmlns:a="${A}" uniqueId="urn:ptica:test:style">${["root", "vennNode1", "revTx"].map((name) => `<dgm:styleLbl name="${name}"><dgm:style><a:lnRef idx="0"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="0"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="tx1"/></a:fontRef></dgm:style></dgm:styleLbl>`).join("")}</dgm:styleDef>`,
      ),
    },
  };
  const frame = createFrame(914400, 914400, 5486400, 3657600),
    frames = smartArtCompositeFrames(art.layout, 1, frame);
  const circle = createShape("circle", "ellipse", frames.get("circle0")!, {
    fill: { kind: "solid", color: { kind: "rgb", value: "4472C4", alpha: 50000 } },
  });
  // The layout gives the text the frame of the circle, and PowerPoint then uses the text area inside the circle.
  const inner = shapeTextRect(circle);
  const textFrame = createFrame(
    circle.frame.x + Math.round(inner.x),
    circle.frame.y + Math.round(inner.y),
    Math.round(inner.cx),
    Math.round(inner.cy),
  );
  const group: GroupElement = {
    type: "group",
    id: "diagram",
    name: "ベン図",
    role: "none",
    description: "",
    frame,
    binding: bindSmartArt(art),
    children: [circle, createTextBox("text", textFrame, createTextBody([createParagraph([createTextRun("企画", { size: 1800 })])]))],
  };
  deck.slides.push(createSlide("s", [group]));
  return deck;
}
