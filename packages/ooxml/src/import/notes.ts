import { a, nodes, p, placeholder, shapeTree, textOf } from "./helpers.ts";
import { NS, type XmlNode } from "./xml.ts";

/** 書式のない文字として残せる属性。これ以外の書式（太字・色など）は、取り込むと失われる。 */
const PLAIN_RUN_ATTRIBUTES = new Set(["lang", "altLang", "sz", "kern", "dirty", "err", "noProof", "smtClean", "smtId", "bmk"]);
/** 既定値と同じで見た目が変わらない属性。資料集では baseline="0" が多い。 */
const DEFAULT_VALUES: Record<string, string[]> = {
  b: ["0", "false"],
  i: ["0", "false"],
  u: ["none"],
  strike: ["noStrike"],
  cap: ["none"],
  baseline: ["0"],
  spc: ["0"],
};
const isFormatting = (key: string, value: string) =>
  !PLAIN_RUN_ATTRIBUTES.has(key) && !(Object.hasOwn(DEFAULT_VALUES, key) && DEFAULT_VALUES[key]!.includes(value));

/**
 * 発表者ノートの本文を、Coreのノート（書式のない文字）にする。本文の入力枠（type="body"）だけを読み、
 * スライドの画像・日付・番号の枠は混ぜない。段落と明示改行は改行に、フィールドは保存済みの表示文字列にする。
 * XMLで表せない文字は書き出せないので除く。
 */
export function readNotes(root: XmlNode): { text: string; formatted: boolean } {
  let formatted = false;
  const bodies = nodes(shapeTree(root)).filter(
    (shape) => shape.namespace === NS.presentation && shape.name === "sp" && placeholder(shape)?.attributes.type === "body",
  );
  const paragraphs: string[] = [];
  for (const body of bodies)
    for (const para of nodes(p(body, "txBody")).filter((n) => n.namespace === NS.drawing && n.name === "p")) {
      let line = "";
      for (const run of nodes(para)) {
        if (run.namespace !== NS.drawing) continue;
        if (run.name === "br") line += "\n";
        else if (run.name === "r" || run.name === "fld") {
          line += textOf(a(run, "t"));
          const props = a(run, "rPr");
          if (props && (Object.entries(props.attributes).some(([key, value]) => isFormatting(key, value)) || nodes(props).length))
            formatted = true;
        }
      }
      paragraphs.push(line);
    }
  // 末尾の空段落は、PowerPointが入力欄に残すもの。本文としては持たない。
  while (paragraphs.length && paragraphs.at(-1) === "") paragraphs.pop();
  const text = [...paragraphs.join("\n")]
    .filter((char) => {
      const code = char.codePointAt(0)!;
      return !((code < 32 && code !== 9 && code !== 10) || code === 0xfffe || code === 0xffff);
    })
    .join("");
  return { text, formatted };
}
