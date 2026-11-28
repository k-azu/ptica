import type { SmartArtCompositeLayout, SmartArtXml } from "./diagram-schema.ts";

/** cupptxの作成用レイアウト。Office組み込みレイアウトの計測値とは別の定義。 */
export const VENN_LAYOUT_ID = "urn:cupptx:layout:venn1";
const DGM = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const DSP = "http://schemas.microsoft.com/office/drawing/2008/diagram";
const xml = (name: string, attributes: Record<string, string> = {}, children: SmartArtXml[] = [], namespace = DGM): SmartArtXml => ({
  name,
  namespace,
  attributes,
  children,
});
const rounded = (value: number) => Number(value.toFixed(12));

/** ネイティブのベン図の配置・配色・補助パーツを生成する。 */
export function createVennDefinition() {
  const variants: SmartArtCompositeLayout["variants"] = [];
  for (let count = 1; count <= 7; count++) {
    const constraints: SmartArtCompositeLayout["variants"][number]["constraints"] = [];
    const slots = Array.from({ length: count }, (_, i) => ({ shape: `circle${i}`, text: `text${i}` }));
    for (let i = 0; i < count; i++) {
      // 作成用に指定した円の配置。項目が増えると中心の周囲へ等間隔に並べる。
      const angle = -Math.PI / 2 + (i * 2 * Math.PI) / count;
      const x = count === 1 ? 0.5 : count === 2 ? 0.325 + i * 0.35 : 0.5 + 0.175 * Math.cos(angle);
      const y = count < 3 ? 0.5 : 0.5 + 0.175 * Math.sin(angle);
      const width = count === 1 ? 0.9 : 0.65;
      for (const [target, w, h] of [
        [slots[i]!.shape, width, width],
        [slots[i]!.text, width * 0.8, width * 0.5],
      ] as const) {
        for (const [type, reference, factor] of [
          ["l", "w", x - w / 2],
          ["t", "h", y - h / 2],
          ["w", "w", w],
          ["h", "h", h],
        ] as const)
          constraints.push({ target, type, reference, factor: rounded(factor) });
      }
    }
    variants.push({ count, aspect: 1, constraints, slots });
  }
  const layout: SmartArtCompositeLayout = { maxChildren: 7, variants };
  const layoutSource = xml("layoutDef", { uniqueId: VENN_LAYOUT_ID }, [
    xml("title", { val: "ベン図", lang: "ja-JP" }),
    xml("layoutNode", { name: "root" }, [
      xml("varLst", {}, [xml("chMax", { val: "7" })]),
      xml(
        "choose",
        {},
        variants.map((variant) =>
          xml("if", { axis: "ch", ptType: "node", func: "cnt", op: "equ", val: String(variant.count) }, [
            xml("alg", { type: "composite" }, [xml("param", { type: "ar", val: "1" })]),
            xml(
              "constrLst",
              {},
              variant.constraints.map((c) =>
                xml("constr", { type: c.type, for: "ch", forName: c.target, refType: c.reference, fact: String(c.factor) }),
              ),
            ),
          ]),
        ),
      ),
      xml("shape", { hideGeom: "1" }),
      xml("presOf"),
      ...Array.from({ length: 7 }, (_, i) =>
        xml("forEach", { axis: "ch", ptType: "node", st: String(i + 1), cnt: "1" }, [
          xml("layoutNode", { name: `circle${i}`, styleLbl: "vennNode1" }, [xml("alg", { type: "sp" }), xml("shape", { type: "ellipse" })]),
          xml("layoutNode", { name: `text${i}`, styleLbl: "revTx" }, [
            xml("alg", { type: "tx" }),
            xml("shape", { type: "rect", hideGeom: "1" }),
          ]),
        ]),
      ),
    ]),
  ]);
  const color = (value: string, alpha?: string) => xml("schemeClr", { val: value }, alpha ? [xml("alpha", { val: alpha }, [], A)] : [], A);
  const accents = ["accent1", "accent2", "accent3", "accent4", "accent5", "accent6"] as const;
  const colorsSource = xml(
    "colorsDef",
    { uniqueId: "urn:cupptx:colors:venn1" },
    ["root", "vennNode1", "revTx"].map((name) =>
      xml("styleLbl", { name }, [
        xml("fillClrLst", {}, name === "vennNode1" ? accents.map((c) => color(c, "50000")) : []),
        xml("linClrLst"),
        xml("effectClrLst"),
        xml("txLinClrLst"),
        xml("txFillClrLst", {}, [color("tx1")]),
        xml("txEffectClrLst"),
      ]),
    ),
  );
  const styleSource = xml(
    "styleDef",
    { uniqueId: "urn:cupptx:style:venn1" },
    ["root", "vennNode1", "revTx"].map((name) =>
      xml("styleLbl", { name }, [
        xml("style", {}, [
          xml("lnRef", { idx: "0" }, [color("accent1")], A),
          xml("fillRef", { idx: "0" }, [color("accent1")], A),
          xml("effectRef", { idx: "0" }, [color("accent1")], A),
          xml("fontRef", { idx: "minor" }, [color("tx1")], A),
        ]),
      ]),
    ),
  );
  const data = xml("dataModel", {}, [
    xml("ptLst", {}, [
      xml("pt", { modelId: "0", type: "doc" }, [xml("prSet", { loTypeId: VENN_LAYOUT_ID }), xml("spPr")]),
      xml("pt", { modelId: "1" }, [xml("prSet"), xml("spPr")]),
      xml("pt", { modelId: "100", type: "pres" }, [xml("prSet", { presAssocID: "0", presName: "root" }), xml("spPr")]),
    ]),
    xml("cxnLst"),
    xml("bg"),
    xml("whole"),
    xml("extLst", {}, [
      xml("ext", { uri: "{C0474E55-96D8-42CC-B3EB-9A4D89B98218}" }, [xml("dataModelExt", { relId: "drawing" }, [], DSP)], A),
    ]),
  ]);
  return { layout, accents, source: { data, layout: layoutSource, colors: colorsSource, style: styleSource } };
}
