import { type Deck, type GroupElement, getTextBody, locateElement, type Operation, setPlainText } from "@ptica/core/engine";
import { deleteSmartArtNode, insertSmartArtNode, moveSmartArtNode, readSmartArt } from "@ptica/extension-smartart";
import { type PropertyIconName, propertyIcon } from "./icon-controls.ts";
import { PropertyFields } from "./property-fields.ts";

/** データ点の編集。表示上の図形を手動で並べる操作とは別に、グラフの順序と自動配置を更新する。 */
export function smartArtFields(
  parent: HTMLElement,
  group: GroupElement,
  deck: () => Deck,
  apply: (run: () => Operation[], label: string) => void,
  editStyle?: (id: string, tab: "style" | "text") => void,
): void {
  const art = readSmartArt(group);
  if (!art) return;
  const doc = parent.ownerDocument;
  const root = parent.closest(".pg-properties") ?? parent;
  const focusItem = (modelId?: string) => {
    doc.defaultView!.requestAnimationFrame(() => {
      if (!root.isConnected) return;
      const current = locateElement(deck(), group.id)?.element;
      const target = modelId ?? (current?.type === "group" ? readSmartArt(current)?.nodes.at(-1)?.modelId : undefined);
      // 並び替えで番号が変わっても同じ項目を追う。別の図へ選択が移っていればフォーカスを奪わない。
      [...root.querySelectorAll<HTMLTextAreaElement>("textarea[data-smart-art-node]")]
        .find((field) => field.dataset.smartArtNode === target && field.dataset.smartArtGroup === group.id)
        ?.focus();
    });
  };
  const header = new PropertyFields(parent, "SmartArt");
  const count = doc.createElement("span");
  count.className = "pg-field-help";
  count.textContent = `${art.nodes.length} / ${art.layout.maxChildren} 項目`;
  const heading = header.parent.querySelector("h3")!;
  heading.classList.add("pg-section-head");
  heading.append(count);
  for (const [i, node] of art.nodes.entries()) {
    const fields = new PropertyFields(parent, `項目${i + 1}`);
    const label = doc.createElement("label");
    label.className = "pg-field pg-field-wide";
    label.textContent = "本文";
    const input = doc.createElement("textarea");
    input.rows = 3;
    input.dataset.smartArtNode = node.modelId;
    input.dataset.smartArtGroup = group.id;
    input.setAttribute("aria-label", `SmartArtの項目${i + 1}`);
    const body = getTextBody(deck(), node.textId);
    input.value = body.paragraphs.map((p) => p.inlines.map((r) => (r.type === "text" ? r.text : "\n")).join("")).join("\n");
    label.append(input);
    fields.parent.append(label);
    input.addEventListener("change", () => apply(() => setPlainText(deck(), node.textId, input.value), "SmartArtの本文を変更"));
    if (editStyle) {
      const styles = doc.createElement("div");
      styles.className = "pg-button-row";
      for (const [text, id, tab] of [
        ["図形の書式", node.shapeId, "style"],
        ["文字の書式", node.textId, "text"],
      ] as const) {
        const control = doc.createElement("button");
        control.type = "button";
        control.className = "pg-link-button";
        control.textContent = text;
        control.setAttribute("aria-label", `項目${i + 1}の${text}`);
        control.onclick = () => editStyle(id, tab);
        styles.append(control);
      }
      fields.parent.append(styles);
    }
    const actions = doc.createElement("div");
    actions.className = "pg-icon-row";
    actions.setAttribute("role", "group");
    actions.setAttribute("aria-label", `項目${i + 1}の操作`);
    const button = (name: string, icon: PropertyIconName, disabled: boolean, run: () => Operation[], focusId = node.modelId) => {
      const control = doc.createElement("button");
      control.type = "button";
      control.className = "pg-icon-action";
      control.title = name;
      control.setAttribute("aria-label", name);
      control.disabled = disabled;
      control.append(propertyIcon(doc, icon));
      control.onclick = () => {
        apply(run, name);
        focusItem(focusId);
      };
      actions.append(control);
    };
    button(`項目${i + 1}を上へ`, "arrowUp", i === 0, () => moveSmartArtNode(deck(), group.id, node.modelId, i - 1));
    button(`項目${i + 1}を下へ`, "arrowDown", i === art.nodes.length - 1, () => moveSmartArtNode(deck(), group.id, node.modelId, i + 1));
    button(
      `項目${i + 1}を削除`,
      "trash",
      art.nodes.length === 1,
      () => deleteSmartArtNode(deck(), group.id, node.modelId),
      (art.nodes[i + 1] ?? art.nodes[i - 1])?.modelId,
    );
    fields.parent.append(actions);
  }
  const add = new PropertyFields(parent);
  add.button("SmartArtの項目を追加", () => {
    apply(() => {
      let number = 1;
      while (locateElement(deck(), `smartart-item-${number}-shape`) || locateElement(deck(), `smartart-item-${number}-text`)) number++;
      return insertSmartArtNode(deck(), group.id, `smartart-item-${number}`, art.nodes.length, "新しい項目");
    }, "SmartArtの項目を追加");
    focusItem();
  });
  add.parent.querySelector("button")!.disabled = art.nodes.length >= art.layout.maxChildren;
}
