import type { AlternateContent, XmlNode } from "./xml.ts";

export const CHART_MODERN_NS = "http://schemas.microsoft.com/office/drawing/2007/8/2/chart";
const C = "http://schemas.openxmlformats.org/drawingml/2006/chart";

/** val以外の属性・子要素は保持を保証できないので、既知の番号だけを読む。 */
export function styleNumber(node: XmlNode | undefined, min: number, max: number): number | undefined {
  if (!node || Object.keys(node.attributes).some((key) => key !== "val") || node.children.some((n) => typeof n !== "string" || n.trim()))
    return;
  const value = node.attributes.val;
  if (!value || !/^\d+$/.test(value)) return;
  const number = Number(value);
  return Number.isInteger(number) && number >= min && number <= max ? number : undefined;
}

/** c14:styleとc:styleの対だけを両方保持する。他のc14機能のChoiceを選択しない。 */
export function resolveChartStyle(content: AlternateContent): XmlNode[] | undefined {
  const { root, parent, node, choices, fallback } = content;
  if (
    root.namespace !== C ||
    root.name !== "chartSpace" ||
    parent !== root ||
    choices.length !== 1 ||
    !fallback ||
    Object.keys(node.attributes).length
  )
    return;
  const choice = choices[0]!;
  if (
    choice.requires.length !== 1 ||
    choice.requires[0] !== CHART_MODERN_NS ||
    Object.keys(choice.node.attributes).some((key) => key !== "Requires") ||
    Object.keys(fallback.attributes).length
  )
    return;
  const onlyElement = (branch: XmlNode) => {
    const children = branch.children.filter((n): n is XmlNode => typeof n !== "string");
    return children.length === 1 && !branch.children.some((n) => typeof n === "string" && n.trim()) ? children[0] : undefined;
  };
  const modern = onlyElement(choice.node),
    legacy = onlyElement(fallback);
  if (
    modern?.namespace !== CHART_MODERN_NS ||
    modern.name !== "style" ||
    legacy?.namespace !== C ||
    legacy.name !== "style" ||
    styleNumber(modern, 101, 148) === undefined ||
    styleNumber(legacy, 1, 48) === undefined
  )
    return;
  return [modern, legacy];
}
