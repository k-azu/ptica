import type { Operation, SlideElement } from "@ptica/core/engine";

/** 要素の名前と代替テキスト。読み上げ・PowerPointの選択ウィンドウ・LLMによる理解に使う。 */
export function elementInfoFields(
  parent: HTMLElement,
  element: SlideElement,
  apply: (run: () => Operation[], label: string) => void,
): void {
  const doc = parent.ownerDocument;
  const section = doc.createElement("section");
  section.className = "pg-fields";
  const heading = doc.createElement("h3");
  heading.textContent = "名前と代替テキスト";
  section.append(heading);
  const name = doc.createElement("input");
  name.maxLength = 256;
  name.value = element.name;
  const description = doc.createElement("textarea");
  description.maxLength = 4096;
  description.rows = 3;
  description.value = element.description;
  description.placeholder = "画像や図形の内容を短く説明します";
  for (const [label, field] of [
    ["名前", name],
    ["代替テキスト", description],
  ] as const) {
    const wrap = doc.createElement("label");
    wrap.className = "pg-field pg-field-wide";
    wrap.textContent = label;
    field.setAttribute("aria-label", label);
    wrap.append(field);
    section.append(wrap);
  }
  const commit = () => {
    const props: { name?: string; description?: string } = {};
    if (name.value !== element.name) props.name = name.value;
    if (description.value !== element.description) props.description = description.value;
    if (Object.keys(props).length) apply(() => [{ type: "setElementProps", elementId: element.id, props }], "名前と代替テキストの変更");
  };
  name.addEventListener("change", commit);
  description.addEventListener("change", commit);
  parent.append(section);
}
