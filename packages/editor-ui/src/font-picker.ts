import { type FontChoice, type FontChoiceOptions, getFontChoices } from "@ptica/canvas";

/** Offers the fonts of the catalog that this browser can show. The one that holds stays, whatever it is. */
function populate(select: HTMLSelectElement, choices: readonly FontChoice[]): void {
  const { value } = select;
  const doc = select.ownerDocument;
  const group = (label: string) => {
    const node = doc.createElement("optgroup");
    node.label = label;
    return node;
  };
  const available = group("利用可能"),
    missing = group("この環境で確認できないフォント"),
    unsupported = group("対応一覧にないフォント");
  const add = (parent: HTMLElement, family: string, label: string) => {
    const option = doc.createElement("option");
    option.value = family;
    option.textContent = label;
    parent.append(option);
    return option;
  };
  for (const font of choices) {
    const parent = !font.supported ? unsupported : font.status === "available" ? available : missing;
    // Another computer may show another font in place of one that the catalog does not have.
    const option = add(parent, font.family, font.supported ? font.family : `${font.family}（未対応）`);
    option.title = `${font.group}${font.status === "available" ? "" : font.status === "unknown" ? "・未確認" : "・この環境で確認できない"}`;
    option.disabled = font.supported && font.status !== "available" && font.family !== value;
  }
  if (value && !choices.some((font) => font.family === value)) add(unsupported, value, `${value}（未対応）`);
  const mixed = [...select.options].filter((option) => !option.value);
  select.replaceChildren(...mixed, ...[available, missing, unsupported].filter((node) => node.children.length));
  select.value = value;
}

export function fontPicker(doc: Document, value: string, options: FontChoiceOptions = {}, mixed = false): HTMLSelectElement {
  const select = doc.createElement("select");
  select.dataset.pticaFont = "true";
  const current = doc.createElement("option");
  current.value = mixed ? "" : value;
  current.textContent = mixed ? "混在" : value;
  current.disabled = mixed;
  select.append(current);
  select.value = current.value;
  select.setAttribute("aria-busy", "true");
  void getFontChoices(doc, mixed ? [] : [value], options)
    .then((choices) => {
      if (select.getAttribute("aria-busy") === "true") populate(select, choices);
    })
    .catch(() => {})
    .finally(() => select.setAttribute("aria-busy", "false"));
  return select;
}
