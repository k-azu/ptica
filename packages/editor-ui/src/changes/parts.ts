// The parts that the list of changes and the comparison share.

/** 元に戻した, for a change or a part of one that is no longer in the document. */
export function takenBackMark(doc: Document): HTMLElement {
  const mark = doc.createElement("span");
  mark.className = "pg-pill";
  mark.textContent = "元に戻した";
  return mark;
}

/**
 * What the person reads beside a button that takes back content which was edited after the change. While it shows, its ID
 * describes the button. A screen reader reads a description also from a hidden node, so a hidden one must not stay there.
 */
export function editedSinceWarning(doc: Document): HTMLElement {
  const text = doc.createElement("span");
  text.className = "pg-compare-warning";
  text.id = `pg-edited-since-${crypto.randomUUID()}`;
  text.textContent = "あとの編集も消えることがあります";
  return text;
}

/** What a host or an agent says, or undefined for a text without words, which the person has nothing to read in. */
export const saidText = (text: string | undefined): string | undefined => (text?.trim() ? text : undefined);

/** Writes a text only when it differs, so that a node the person is reading or using stays as it is. */
export function setText(node: HTMLElement, text: string): void {
  if (node.textContent !== text) node.textContent = text;
}

/**
 * Puts nodes in a parent in this order. Nodes that leave go first, and only the nodes out of place move after that, so
 * that a focused control that stays never leaves the document and keeps the focus.
 */
export function reconcile(parent: HTMLElement, nodes: readonly Node[]): void {
  const keep = new Set(nodes);
  for (const child of [...parent.childNodes]) if (!keep.has(child)) child.remove();
  nodes.forEach((node, index) => {
    const at = parent.childNodes[index];
    if (at !== node) parent.insertBefore(node, at ?? null);
  });
}
