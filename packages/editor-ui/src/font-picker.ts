import { type FontChoice, type FontChoiceOptions, getFontChoices } from "@ptica/canvas";

function populate(select: HTMLSelectElement, choices: readonly FontChoice[]): void {
  const value = select.value;
  const doc = select.ownerDocument;
  const group = (label: string) => {
    const node = doc.createElement("optgroup");
    node.label = label;
    return node;
  };
  const available = group("利用可能"),
    missing = group("この環境で確認できないフォント"),
    unsupported = group("対応一覧にないフォント");
  for (const font of choices) {
    const option = doc.createElement("option");
    option.value = font.family;
    // 一覧に無いフォントは名前を保ったまま選べるが、開く環境で置き換わりうることを示す。
    option.textContent = font.supported ? font.family : `${font.family}（未対応）`;
    option.title = `${font.group}${font.status === "available" ? "" : font.status === "unknown" ? "・未確認" : "・この環境で確認できない"}`;
    // 一覧のフォントは、この環境で読み込めるものだけを新たに選べる（現在値は保つ）。
    option.disabled = font.supported && font.status !== "available" && font.family !== value;
    (!font.supported ? unsupported : font.status === "available" ? available : missing).append(option);
  }
  if (!choices.some((font) => font.family === value)) {
    const option = doc.createElement("option");
    option.value = value;
    option.textContent = `${value}（未対応）`;
    unsupported.append(option);
  }
  select.replaceChildren(...[available, missing, unsupported].filter((node) => node.children.length));
  select.value = value;
  select.title = `${select.value}・${[...select.options].find((o) => o.selected)?.parentElement?.getAttribute("label") ?? ""}`;
  select.setAttribute("aria-busy", "false");
}
export function fontPicker(doc: Document, value: string, options: FontChoiceOptions = {}): HTMLSelectElement {
  const select = doc.createElement("select");
  select.dataset.pticaFont = "true";
  const current = doc.createElement("option");
  current.value = value;
  current.textContent = value;
  select.append(current);
  select.value = value;
  select.title = value;
  select.addEventListener("change", () => {
    select.title = select.value;
  });
  select.setAttribute("aria-busy", "true");
  void getFontChoices(doc, [value], options)
    .then((choices) => {
      if (select.getAttribute("aria-busy") === "true") populate(select, choices);
    })
    .catch(() => {
      select.setAttribute("aria-busy", "false");
    });
  return select;
}
